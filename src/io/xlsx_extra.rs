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
    let re = regex::Regex::new(r"<(?:\w+:)?externalReference\s[^>]*>").unwrap();
    let mut out = vec![];
    for m in re.find_iter(&wbxml) {
        let part = part_of(&wbxml, m.as_str(), &rels);
        let raw = raw_target(&mut z, &part).unwrap_or_default();
        out.push(clean_target(&raw));
    }
    out
}

fn part_of(_wbxml: &str, tag: &str, rels: &HashMap<String, (String, String)>) -> String {
    attr(tag, "id").and_then(|id| rels.get(&id).cloned()).map(|t| t.0).unwrap_or_default()
}

/// The link path exactly as written in the external link's relationships (rels_of resolves
/// relative targets as parts, which is wrong for files outside the package).
fn raw_target(z: &mut zip::ZipArchive<std::fs::File>, part: &str) -> Option<String> {
    let (dir, file) = part.rsplit_once('/')?;
    let xml = read_part(z, &format!("{}/_rels/{}.rels", dir, file))?;
    let re = regex::Regex::new(r"<(?:\w+:)?Relationship\s[^>]*>").unwrap();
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
    let Some(m) = regex::Regex::new(r"<(?:\w+:)?calcPr\s[^>]*>").unwrap().find(&x) else { return };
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
    let Some(mut z) = open(path) else { return };
    let Some(wbxml) = read_part(&mut z, "xl/workbook.xml") else { return };
    let wb_rels = rels_of(&mut z, "xl/workbook.xml");
    let re = regex::Regex::new(r"<(?:\w+:)?sheet\s[^>]*>").unwrap();
    let sheets: Vec<(String, String)> = re.find_iter(&wbxml).filter_map(|m| Some((attr(m.as_str(), "name")?, attr(m.as_str(), "id")?))).collect();
    // print areas are defined names local to a sheet
    let dn = regex::Regex::new(r#"(?s)<(?:\w+:)?definedName\s([^>]*)>(.*?)</(?:\w+:)?definedName>"#).unwrap();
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
    for (name, rid) in sheets {
        let Some(si) = wb.sheet_index(&name) else { continue };
        let Some((part, _)) = wb_rels.get(&rid).cloned() else { continue };
        if let Some(full) = read_part(&mut z, &part) {
            read_outline(&full, &mut wb.sheets[si]);
            // page settings sit before and after the cell data; skip the (possibly huge) middle
            let sx = match (full.find("<sheetData"), full.rfind("</sheetData>")) {
                (Some(a), Some(b)) if b > a => format!("{}{}", &full[..a], &full[b..]),
                _ => full,
            };
            let pg = &mut wb.sheets[si].page;
            if let Some(m) = regex::Regex::new(r"<(?:\w+:)?pageSetup\s[^>]*>").unwrap().find(&sx) {
                let t = m.as_str();
                if let Some(p) = attr(t, "paperSize").and_then(|v| v.parse::<u32>().ok()) {
                    pg.paper = Paper::from_excel(p);
                }
                pg.landscape = attr(t, "orientation").as_deref() == Some("landscape");
                if let Some(s) = attr(t, "scale").and_then(|v| v.parse::<u32>().ok()) {
                    pg.scale = s.clamp(10, 400);
                }
                let fit = regex::Regex::new(r#"<(?:\w+:)?pageSetUpPr\s[^>]*fitToPage="(1|true)""#).unwrap().is_match(&sx);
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
            if let Some(m) = regex::Regex::new(r"<(?:\w+:)?pageMargins\s[^>]*>").unwrap().find(&sx) {
                let t = m.as_str();
                let g = |a: &str, d: f32| attr(t, a).and_then(|v| v.parse::<f32>().ok()).unwrap_or(d);
                pg.margins = [g("top", 0.75), g("bottom", 0.75), g("left", 0.7), g("right", 0.7)];
            }
            if let Some(m) = regex::Regex::new(r"<(?:\w+:)?printOptions\s[^>]*>").unwrap().find(&sx) {
                let t = m.as_str();
                let on = |a: &str| matches!(attr(t, a).as_deref(), Some("1") | Some("true"));
                pg.gridlines = on("gridLines");
                pg.headings = on("headings");
                pg.center_h = on("horizontalCentered");
            }
            pg.page_numbers = sx.contains("&amp;P") || sx.contains("&P");
            // manual page breaks and the Page Break Preview view
            for (tag, cols) in [("rowBreaks", false), ("colBreaks", true)] {
                let re_b = regex::Regex::new(&format!(r"(?s)<(?:\w+:)?{0}[\s>].*?</(?:\w+:)?{0}>", tag)).unwrap();
                if let Some(m) = re_b.find(&sx) {
                    let re_k = regex::Regex::new(r"<(?:\w+:)?brk\s[^>]*>").unwrap();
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
            if let Some(m) = regex::Regex::new(r"<(?:\w+:)?sheetView\s[^>]*>").unwrap().find(&sx) {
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
            let re_c = regex::Regex::new(r#"(?s)<(?:\w+:)?comment\s([^>]*)>(.*?)</(?:\w+:)?comment>"#).unwrap();
            for c in re_c.captures_iter(&cx) {
                let tag = format!(" {}", &c[1]);
                let Some(r) = attr(&tag, "ref").and_then(|r| parse_range(&r)) else { continue };
                let author = attr(&tag, "authorId").and_then(|a| a.parse::<usize>().ok()).and_then(|a| authors.get(a).cloned()).unwrap_or_default();
                let re_t = regex::Regex::new(r"(?s)<(?:\w+:)?t(?:\s[^>]*)?>(.*?)</(?:\w+:)?t>").unwrap();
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
    let re = regex::Regex::new(r#"(?s)<((?:\w+:)?dataValidation)\s([^>]*?)(/>|>(.*?)</(?:\w+:)?dataValidation>)"#).unwrap();
    let re_f = |n: &str| regex::Regex::new(&format!(r#"(?s)<(?:\w+:)?formula{}>(.*?)</(?:\w+:)?formula{}>"#, n, n)).unwrap();
    let (rf1, rf2) = (re_f("1"), re_f("2"));
    let re_xf = regex::Regex::new(r#"(?s)<(?:\w+:)?f>(.*?)</(?:\w+:)?f>"#).unwrap();
    let re_sq = regex::Regex::new(r#"(?s)<(?:\w+:)?sqref>(.*?)</(?:\w+:)?sqref>"#).unwrap();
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
            input_title: a("promptTitle"),
            input_msg: a("prompt"),
            show_error: on("showErrorMessage", false),
            alert: match a("errorStyle").as_str() {
                "warning" => DvAlert::Warning,
                "information" => DvAlert::Information,
                _ => DvAlert::Stop,
            },
            error_title: a("errorTitle"),
            error_msg: a("error"),
        };
        // dates and times are stored as serial numbers: show them as such in the dialog
        if matches!(v.kind, DvKind::Date | DvKind::Time) {
            for f in [&mut v.f1, &mut v.f2] {
                if let Ok(n) = f.parse::<f64>() {
                    let fmt = if v.kind == DvKind::Date { "dd/mm/yyyy" } else { "hh:mm:ss" };
                    *f = crate::numfmt::format_number(n, fmt).text;
                }
            }
        }
        out.push(v);
    }
    out
}

fn esc(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

/// After rust_xlsxwriter has written the file: add the external link parts for `books`
/// (path, sheet names) and the calculation mode.
pub fn post_process(path: &Path, books: &[(String, Vec<String>)], wb: &Workbook) -> Result<(), String> {
    let manual_calc = wb.manual_calc || wb.iterate;
    if books.is_empty() && !manual_calc {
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
    if manual_calc {
        let mut attrs = String::new();
        if wb.manual_calc {
            attrs.push_str(r#" calcMode="manual""#);
        }
        if wb.iterate {
            attrs.push_str(&format!(r#" iterate="1" iterateCount="{}" iterateDelta="{}""#, wb.iterate_count, wb.iterate_delta));
        }
        text(&mut parts, "xl/workbook.xml", &|s: String| {
            let re = regex::Regex::new(r"<calcPr([^>]*?)(/?)>").unwrap();
            if re.is_match(&s) {
                re.replace(&s, format!("<calcPr$1{}$2>", attrs).as_str()).to_string()
            } else {
                s.replacen("</workbook>", &format!("<calcPr{}/></workbook>", attrs), 1)
            }
        });
    }
    let tmp = path.with_extension("tabula-tmp");
    {
        let f = std::fs::File::create(&tmp).map_err(e)?;
        let mut w = zip::ZipWriter::new(f);
        let opts = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        for (n, b) in &parts {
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
    let re_row = regex::Regex::new(r"<(?:\w+:)?row\s[^>]*>").unwrap();
    for m in re_row.find_iter(xml) {
        let tag = m.as_str();
        if !tag.contains("outlineLevel") {
            continue;
        }
        if let (Some(l), Some(r)) = (level(tag), attr(tag, "r").and_then(|v| v.parse::<u32>().ok()).filter(|r| *r > 0)) {
            sh.row_outline.insert(r - 1, l);
        }
    }
    let re_col = regex::Regex::new(r"<(?:\w+:)?col\s[^>]*>").unwrap();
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
