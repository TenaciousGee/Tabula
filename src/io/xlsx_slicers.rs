//! Slicers and timelines in .xlsx files.
//!
//! Each is in four places: a frame in the sheet's drawing, a view (its caption, columns and so
//! on), a cache (which reports or table it filters, and its items), and lists in the extensions
//! of the workbook and the sheet. What a report's slicer hides is in the report as well, and
//! what a table's hides only in the table's own filter.

use super::xlsx_charts::{cached_re, elements, parse_marker, prefixed, read_part, rels_of};
use super::xlsx_extra::{edit_sheet, esc, sheet_files, sheet_parts};
use super::xlsx_pivots::{Placed, iso, name_attr, serial_of};
use super::xlsx_styles::{Node, parse_xml};
use crate::slicer::{Empty, ItemState, KeptCache, Slicer, Timeline, View, level_of, table_of};
use crate::workbook::{Sheet, Workbook};
use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;
use std::path::Path;
use std::sync::Arc;

const EMU: f32 = 9525.0;
const X: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const X15: &str = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const RELS: &str = "http://schemas.microsoft.com/office/2007/relationships";
const RELS15: &str = "http://schemas.microsoft.com/office/2011/relationships";
const HEAD: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

type Zip = zip::ZipArchive<std::fs::File>;
type Parts = Vec<(String, Vec<u8>)>;

// ---------------------------------------------------------------------------
// Reading
// ---------------------------------------------------------------------------

/// What joins a report to a slicer or timeline.
pub struct Link {
    pub cache: String,
    pub field: String,
    /// By sheet and name.
    pub pivots: Vec<(usize, String)>,
    pub dates: bool,
    /// The dates a timeline has chosen, both included.
    pub range: Option<(f64, f64)>,
}

struct Cache {
    name: String,
    field: String,
    xml: String,
    node: Node,
    dates: bool,
}

fn decode(s: Option<&str>) -> String {
    super::xlsx_fast::decode_x(s.unwrap_or("").to_string())
}

fn caches(z: &mut Zip) -> Vec<Cache> {
    let mut parts: Vec<(String, bool)> = rels_of(z, "xl/workbook.xml").into_values().filter(|r| r.1.ends_with("/slicerCache") || r.1.ends_with("/timelineCache")).map(|r| (r.0, r.1.ends_with("/timelineCache"))).collect();
    parts.sort();
    let mut out = vec![];
    for (part, dates) in parts {
        let Some(xml) = read_part(z, &part) else { continue };
        let Some(node) = parse_xml(xml.as_bytes()).and_then(|n| n.kids.into_iter().find(|k| k.name.ends_with("CacheDefinition"))) else { continue };
        out.push(Cache { name: decode(node.get("name")), field: decode(node.get("sourceName")), xml, node, dates });
    }
    out
}

/// The sheet each `sheetId` stands for.
fn sheet_ids(z: &mut Zip, wb: &Workbook) -> HashMap<String, usize> {
    let Some(doc) = read_part(z, "xl/workbook.xml").and_then(|x| parse_xml(x.as_bytes())) else { return HashMap::new() };
    let mut all = vec![];
    doc.find_all("sheet", &mut all);
    all.into_iter().filter_map(|s| Some((s.get("sheetId")?.to_string(), wb.sheet_index(s.get("name")?)?))).collect()
}

fn joined(c: &Cache, ids: &HashMap<String, usize>) -> Vec<(usize, String)> {
    let mut all = vec![];
    if let Some(p) = c.node.kid("pivotTables") {
        p.find_all("pivotTable", &mut all);
    }
    all.into_iter().filter_map(|p| Some((*ids.get(p.get("tabId")?)?, p.get("name")?.to_string()))).collect()
}

/// The dates in an element of a timeline's state.
fn dates_in(c: &Cache, name: &str) -> Option<(f64, f64)> {
    let r = c.node.kid("state")?.kid(name)?;
    Some((serial_of(r.get("startDate")?)?.floor(), serial_of(r.get("endDate")?)?.floor()))
}

/// Reads what joins the reports to slicers, before the reports themselves are read.
pub fn links(z: &mut Zip, wb: &Workbook) -> Vec<Link> {
    let ids = sheet_ids(z, wb);
    caches(z).iter().map(|c| Link { cache: c.name.clone(), field: c.field.clone(), pivots: joined(c, &ids), dates: c.dates, range: dates_in(c, "selection").filter(|_| c.dates) }).collect()
}

/// Reads the slicers and timelines, once the tables and reports are in place.
pub fn read(path: &Path, wb: &mut Workbook) {
    let Some(mut z) = std::fs::File::open(path).ok().and_then(|f| zip::ZipArchive::new(f).ok()) else { return };
    if !z.file_names().any(|n| n.contains("slicerCache") || n.contains("timelineCache")) {
        crate::slicer::tidy(wb);
        return;
    }
    let caches = caches(&mut z);
    // Excel makes a name for each, which isn't one that anybody gave
    let names: HashSet<String> = caches.iter().map(|c| c.name.to_lowercase()).collect();
    wb.names.retain(|d| !names.contains(&d.name.to_lowercase()));
    let ids = sheet_ids(&mut z, wb);
    let sheets = sheet_parts(&mut z).unwrap_or_default();
    // the tables, by the numbers they have in the file
    let mut tables: HashMap<String, (usize, usize, Vec<String>)> = HashMap::new();
    for (name, part) in &sheets {
        let Some(si) = wb.sheet_index(name) else { continue };
        for (p, _) in rels_of(&mut z, part).into_values().filter(|r| r.1.ends_with("/table")) {
            let Some(t) = read_part(&mut z, &p).and_then(|x| parse_xml(x.as_bytes())).and_then(|d| d.kid("table").cloned()) else { continue };
            let columns = t.kid("tableColumns").map(|c| c.all("tableColumn").map(|c| c.get("id").unwrap_or("").to_string()).collect()).unwrap_or_default();
            let named = t.get("displayName").or(t.get("name")).unwrap_or("");
            if let (Some(id), Some(k)) = (t.get("id"), wb.sheets[si].tables.iter().position(|x| x.name.eq_ignore_ascii_case(named))) {
                tables.insert(id.to_string(), (si, k, columns));
            }
        }
    }
    // what each cache turns out to be: the name it goes by here, and its settings
    struct Found {
        cache: String,
        desc: bool,
        empty: Empty,
        kept: Option<Arc<KeptCache>>,
    }
    let mut found: HashMap<String, Result<Found, String>> = HashMap::new();
    for c in &caches {
        let (mut exts, mut tabular) = (vec![], vec![]);
        c.node.find_all("tableSlicerCache", &mut exts);
        c.node.find_all("tabular", &mut tabular);
        let mut hide = vec![];
        c.node.find_all("slicerCacheHideItemsWithNoData", &mut hide);
        let how = exts.first().or(tabular.first()).copied();
        let empty = match how.and_then(|h| h.get("crossFilter")) {
            _ if !hide.is_empty() => Empty::Hidden,
            Some("none") => Empty::Same,
            Some("showItemsWithNoData") => Empty::Pale,
            _ => Empty::Last,
        };
        let desc = how.is_some_and(|h| h.get("sortOrder") == Some("descending"));
        let here = joined(c, &ids);
        let made = if let Some(t) = exts.first() {
            let at = t.get("tableId").and_then(|i| tables.get(i)).and_then(|(si, k, cols)| Some((*si, *k, cols.iter().position(|x| Some(x.as_str()) == t.get("column"))?)));
            match at.and_then(|(si, k, i)| wb.sheets[si].tables[k].columns.get_mut(i)) {
                Some(col) => {
                    // two for one column are two views of the same thing
                    if col.slicer.is_empty() {
                        col.slicer = c.name.clone();
                    }
                    Ok((col.slicer.clone(), None))
                }
                None => Err("the table it filters isn't there".to_string()),
            }
        } else if wb.sheets.iter().any(|s| s.pivots.iter().any(|p| p.slices.iter().any(|x| x.cache == c.name))) {
            Ok((c.name.clone(), None))
        } else if wb.sheets.iter().any(|s| s.kept_pivots.iter().any(|k| k.slicers.contains(&c.name))) {
            let report = here.iter().find_map(|(si, n)| wb.sheets[*si].kept_pivots.iter().find(|k| k.name == *n && k.slicers.contains(&c.name))).map(|k| k.cache.clone());
            Ok((c.name.clone(), Some(Arc::new(KeptCache { xml: c.xml.clone(), view: kept_view(c, report.as_deref().unwrap_or("")) }))))
        } else if here.is_empty() {
            Err("it's made from a data model".into())
        } else {
            Err("the PivotTable it filters is made from data outside this workbook".into())
        };
        found.insert(c.name.clone(), made.map(|(cache, kept)| Found { cache, desc, empty, kept }));
    }
    let mut lost = vec![];
    for (name, part) in &sheets {
        let Some(si) = wb.sheet_index(name) else { continue };
        let rels = rels_of(&mut z, part);
        let places = rels.values().filter(|r| r.1.ends_with("/drawing")).map(|r| r.0.clone()).collect::<Vec<_>>().iter().flat_map(|d| frames(&mut z, d, &wb.sheets[si])).collect::<Vec<_>>();
        let mut views: Vec<String> = rels.into_values().filter(|r| r.1.ends_with("/slicer") || r.1.ends_with("/timeline")).map(|r| r.0).collect();
        views.sort();
        for v in views {
            let Some(doc) = read_part(&mut z, &v).and_then(|x| parse_xml(x.as_bytes())) else { continue };
            let (mut a, mut b) = (vec![], vec![]);
            doc.find_all("slicer", &mut a);
            doc.find_all("timeline", &mut b);
            for (n, dates) in a.into_iter().map(|n| (n, false)).chain(b.into_iter().map(|n| (n, true))) {
                let own = decode(n.get("name"));
                let caption = n.get("caption").map(|c| decode(Some(c))).unwrap_or_else(|| own.clone());
                let from = decode(n.get("cache"));
                let f = match found.get(&from) {
                    Some(Ok(f)) => f,
                    why => {
                        let why = why.and_then(|w| w.as_ref().err()).map_or("what it filters isn't in the file", |w| w.as_str());
                        lost.push(format!("the {} '{}' on '{}' ({})", if dates { "timeline" } else { "slicer" }, caption, wb.sheets[si].name, why));
                        continue;
                    }
                };
                let place = places.iter().find(|p| p.0 == own).map(|p| p.1).unwrap_or((0, 0, 0.0, 0.0, 192.0, 255.0));
                let s = Slicer {
                    cache: f.cache.clone(),
                    caption,
                    field: caches.iter().find(|c| c.name == from).map(|c| c.field.clone()).unwrap_or_default(),
                    col: place.0,
                    row: place.1,
                    dx: place.2,
                    dy: place.3,
                    w: place.4.max(40.0),
                    h: place.5.max(30.0),
                    header: n.on(if dates { "showHeader" } else { "showCaption" }, true),
                    style: n.get("style").unwrap_or(if dates { "TimeSlicerStyleLight1" } else { "SlicerStyleLight1" }).to_string(),
                    locked: n.on("lockedPosition", false),
                    columns: n.num("columnCount").unwrap_or(1).clamp(1, 20000),
                    item_h: n.num::<f32>("rowHeight").map_or(25.0, |h| h / EMU).clamp(8.0, 400.0),
                    start: n.num("startItem").unwrap_or(0),
                    desc: f.desc,
                    empty: f.empty,
                    dates: dates.then(|| Timeline {
                        level: n.num::<u8>("level").unwrap_or(2).min(3),
                        from: n.get("scrollPosition").and_then(serial_of).unwrap_or(0.0),
                        label: n.on("showSelectionLabel", true),
                        levels: n.on("showTimeLevel", true),
                        bar: n.on("showHorizontalScrollbar", true),
                    }),
                    kept: f.kept.clone(),
                    name: own,
                };
                // (an item is given by its number, and lines are what's scrolled)
                let s = Slicer { start: s.start / s.columns as usize, ..s };
                wb.sheets[si].slicers.push(s);
            }
        }
        // from the back to the front, as the drawing has them
        wb.sheets[si].slicers.sort_by_key(|s| places.iter().position(|p| p.0 == s.name));
    }
    wb.lost.extend(lost);
    crate::slicer::tidy(wb);
}

/// Where each frame of a drawing is, by name: its cell, the place in that, and its size.
fn frames(z: &mut Zip, part: &str, sh: &Sheet) -> Vec<(String, (u32, u32, f32, f32, f32, f32))> {
    let Some(xml) = read_part(z, part).map(|x| prefixed(x, "xdr", "drawingml/2006/spreadsheetDrawing")) else { return vec![] };
    let named = cached_re(r#"<(?:\w+:)?(?:slicer|timeslicer)\s[^>]*?\bname="([^"]*)""#).unwrap();
    let size = cached_re(r#"<(?:xdr|a):ext\s[^>]*cx="(\d+)"[^>]*cy="(\d+)""#).unwrap();
    let mut out = vec![];
    for tag in ["xdr:twoCellAnchor", "xdr:oneCellAnchor", "xdr:absoluteAnchor"] {
        for body in elements(&xml, tag) {
            let Some(name) = named.captures(body).map(|c| decode(Some(&super::xlsx_charts::unxml(&c[1])))) else { continue };
            let from = elements(body, "xdr:from").into_iter().next().and_then(parse_marker).unwrap_or((0, 0, 0.0, 0.0));
            let to = elements(body, "xdr:to").into_iter().next().and_then(parse_marker);
            let ext = size.captures_iter(body).map(|c| (c[1].parse::<f32>().unwrap_or(0.0) / EMU, c[2].parse::<f32>().unwrap_or(0.0) / EMU)).find(|e| e.0 > 1.0 && e.1 > 1.0);
            // the size it was last drawn at is in what's shown by older versions of Excel
            let (w, h) = match to.filter(|_| ext.is_none()) {
                Some(t) => ((from.0..t.0).map(|c| sh.col_width(c)).sum::<f32>() - from.2 as f32 + t.2 as f32, (from.1..t.1).map(|r| sh.row_height(r)).sum::<f32>() - from.3 as f32 + t.3 as f32),
                None => ext.unwrap_or((192.0, 255.0)),
            };
            // (it can be said to be further into its cell than the cell goes)
            let (c, x) = beyond(&|c| sh.col_width(c), from.0, from.2 as f32, 0.0, crate::address::MAX_COLS);
            let (r, y) = beyond(&|r| sh.row_height(r), from.1, from.3 as f32, 0.0, crate::address::MAX_ROWS);
            out.push((name, (c, r, x as f32 / EMU, y as f32 / EMU, w, h)));
        }
    }
    out
}

/// What a slicer shows of a report that's only kept, as the file has it.
fn kept_view(c: &Cache, report: &str) -> View {
    let range = dates_in(c, "selection");
    if c.dates {
        return View { items: vec![], range, bounds: dates_in(c, "bounds").unwrap_or_default(), filtered: range.is_some() };
    }
    let doc = parse_xml(report.as_bytes()).unwrap_or_default();
    let mut fields = vec![];
    doc.find_all("cacheField", &mut fields);
    let field = fields.into_iter().find(|f| decode(f.get("name")).eq_ignore_ascii_case(&c.field));
    let list = field.and_then(|f| f.kid("fieldGroup").and_then(|g| g.kid("groupItems")).or_else(|| f.kid("sharedItems")));
    let label = |x: usize| -> String {
        let Some(k) = list.and_then(|l| l.kids.get(x)) else { return format!("Item {}", x + 1) };
        match k.name.as_str() {
            "m" => "(blank)".into(),
            "d" => k.get("v").and_then(serial_of).map_or(String::new(), |d| crate::numfmt::format_number(d, "dd/mm/yyyy").text),
            "b" => if k.on("v", false) { "TRUE" } else { "FALSE" }.into(),
            _ => decode(k.get("v")),
        }
    };
    let mut all = vec![];
    c.node.find_all("i", &mut all);
    let items: Vec<ItemState> = all
        .into_iter()
        .map(|i| {
            let x = i.num::<usize>("x").unwrap_or(0);
            ItemState { key: x.to_string(), text: label(x), on: i.on("s", false), data: !i.on("nd", false) }
        })
        .collect();
    View { filtered: items.iter().any(|i| !i.on), items, ..Default::default() }
}

// ---------------------------------------------------------------------------
// Writing
// ---------------------------------------------------------------------------

/// Adds an extension to the end of a part, whose last tag is `</root>`.
pub(super) fn extend(xml: String, root: &str, ext: &str) -> String {
    let close = format!("</{}>", root);
    let end = xml.rfind(&close).unwrap_or(xml.len());
    // the part's own list of them is the last thing in it
    match xml[..end].trim_end().strip_suffix("</extLst>") {
        Some(a) => format!("{}{}</extLst>{}", a, ext, &xml[end..]),
        None => format!("{}<extLst>{}</extLst>{}", &xml[..end], ext, &xml[end..]),
    }
}

/// The cell and the place in it, in the file's units, so many pixels on from another.
fn beyond(size: &dyn Fn(u32) -> f32, mut i: u32, off: f32, more: f32, most: u32) -> (u32, i64) {
    let mut x = off + more;
    while i + 1 < most && x >= size(i) {
        x -= size(i);
        i += 1;
    }
    (i, (x.max(0.0) * EMU).round() as i64)
}

/// Adds the workbook's slicers and timelines to a saved file. `placed` is the reports in it.
pub fn add(parts: &mut Parts, wb: &Workbook, placed: &[Placed]) {
    if !crate::slicer::any(wb) {
        return;
    }
    let files = sheet_files(parts);
    let text = |parts: &Parts, n: &str| parts.iter().find(|p| p.0 == n).map(|p| String::from_utf8_lossy(&p.1).to_string());
    let ids: Vec<String> = cached_re(r"<sheet\s[^>]*>").unwrap().find_iter(&text(parts, "xl/workbook.xml").unwrap_or_default()).filter_map(|m| super::xlsx_charts::attr(m.as_str(), "sheetId")).collect();
    let tab = |si: usize| ids.get(si).cloned().unwrap_or_else(|| (si + 1).to_string());
    // tables are numbered as they were written
    let table_id = |si: usize, k: usize| wb.sheets[..si].iter().map(|s| s.tables.len()).sum::<usize>() + k + 1;
    let (mut types, mut book_rels, mut names) = (String::new(), String::new(), String::new());
    let (mut of_pivots, mut of_tables, mut of_dates) = (String::new(), String::new(), String::new());
    let (mut n_caches, mut n_times) = (0, 0);
    // by the cache's name here, what the file has it as; a table's slicers each get their own
    let mut done: HashMap<String, String> = HashMap::new();
    let mut taken: HashSet<String> = crate::slicer::all(wb).map(|s| s.cache.to_lowercase()).collect();
    let mut views: Vec<(usize, &Slicer, String, u8)> = vec![];
    for (si, sh) in wb.sheets.iter().enumerate() {
        for s in &sh.slicers {
            let of_table = table_of(wb, &s.cache);
            let kind = if s.dates.is_some() { 2 } else { of_table.is_some() as u8 };
            if let Some(c) = done.get(&s.cache).filter(|_| kind != 1) {
                views.push((si, s, c.clone(), kind));
                continue;
            }
            let mut name = s.cache.clone();
            if done.contains_key(&s.cache) {
                let mut k = 1;
                while !taken.insert(name.to_lowercase()) {
                    name = format!("{}{}", s.cache, k);
                    k += 1;
                }
            }
            let Some(xml) = cache_xml(wb, s, &name, of_table.map(|(a, b, c)| (table_id(a, b), c + 1)), placed, &tab) else { continue };
            done.insert(s.cache.clone(), name.clone());
            let (part, ty) = if kind == 2 {
                n_times += 1;
                (format!("timelineCaches/timelineCache{}.xml", n_times), "timelineCache")
            } else {
                n_caches += 1;
                (format!("slicerCaches/slicerCache{}.xml", n_caches), "slicerCache")
            };
            let id = format!("rIdSlicer{}", n_caches + n_times);
            let _ = write!(types, "<Override PartName=\"/xl/{}\" ContentType=\"application/vnd.ms-excel.{}+xml\"/>", part, ty);
            let _ = write!(book_rels, "<Relationship Id=\"{}\" Type=\"{}/{}\" Target=\"{}\"/>", id, if kind == 2 { RELS15 } else { RELS }, ty, part);
            let _ = write!(names, "<definedName name=\"{}\">#N/A</definedName>", esc(&name));
            match kind {
                0 => write!(of_pivots, "<x14:slicerCache r:id=\"{}\"/>", id),
                1 => write!(of_tables, "<x14:slicerCache r:id=\"{}\"/>", id),
                _ => write!(of_dates, "<x15:timelineCacheRef r:id=\"{}\"/>", id),
            }
            .ok();
            parts.push((format!("xl/{}", part), xml.into_bytes()));
            views.push((si, s, name, kind));
        }
    }
    if views.is_empty() {
        return;
    }
    let (mut n_views, mut n_lines) = (0, 0);
    for si in 0..wb.sheets.len() {
        let Some(file) = files.get(si).cloned() else { continue };
        let mine: Vec<_> = views.iter().filter(|v| v.0 == si).collect();
        if mine.is_empty() {
            continue;
        }
        let mut exts = String::new();
        for kind in 0..3u8 {
            let list: String = mine.iter().filter(|v| v.3 == kind).map(|(_, s, cache, _)| view_xml(wb, s, cache)).collect();
            if list.is_empty() {
                continue;
            }
            let (part, id, xml, ty, rel) = if kind == 2 {
                n_lines += 1;
                (format!("timelines/timeline{}.xml", n_lines), format!("rIdTimeline{}", n_lines), format!("{}<timelines xmlns=\"{}\" xmlns:mc=\"{}\" mc:Ignorable=\"x\" xmlns:x=\"{}\">{}</timelines>", HEAD, X15, MC, X, list), "timeline", RELS15)
            } else {
                n_views += 1;
                (format!("slicers/slicer{}.xml", n_views), format!("rIdSlicers{}", n_views), format!("{}<slicers xmlns=\"{}\" xmlns:mc=\"{}\" mc:Ignorable=\"x\" xmlns:x=\"{}\">{}</slicers>", HEAD, X14, MC, X, list), "slicer", RELS)
            };
            let _ = write!(types, "<Override PartName=\"/xl/{}\" ContentType=\"application/vnd.ms-excel.{}+xml\"/>", part, ty);
            edit_sheet(parts, &file, "", "", &format!("<Relationship Id=\"{}\" Type=\"{}/{}\" Target=\"../{}\"/>", id, rel, ty, part));
            exts.push_str(&match kind {
                0 => format!("<ext uri=\"{{A8765BA9-456A-4dab-B4F3-ACF838C121DE}}\" xmlns:x14=\"{}\"><x14:slicerList><x14:slicer r:id=\"{}\"/></x14:slicerList></ext>", X14, id),
                1 => format!("<ext uri=\"{{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}}\" xmlns:x15=\"{}\"><x14:slicerList xmlns:x14=\"{}\"><x14:slicer r:id=\"{}\"/></x14:slicerList></ext>", X15, X14, id),
                _ => format!("<ext uri=\"{{7E03D99C-DC04-49d9-9315-930204A7B6E9}}\" xmlns:x15=\"{}\"><x15:timelineRefs><x15:timelineRef r:id=\"{}\"/></x15:timelineRefs></ext>", X15, id),
            });
            parts.push((format!("xl/{}", part), xml.into_bytes()));
        }
        draw(parts, &file, &wb.sheets[si], &mine.iter().map(|v| (v.1, v.3)).collect::<Vec<_>>(), &mut types);
        if let Some(p) = parts.iter_mut().find(|p| p.0 == file) {
            let s = extend(String::from_utf8_lossy(&p.1).to_string(), "worksheet", &exts);
            let s = if s.contains("xmlns:r=") { s } else { s.replacen("<worksheet ", "<worksheet xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" ", 1) };
            p.1 = s.into_bytes();
        }
    }
    let mut edit = |n: &str, f: &dyn Fn(String) -> String| {
        if let Some(p) = parts.iter_mut().find(|p| p.0 == n) {
            p.1 = f(String::from_utf8_lossy(&p.1).to_string()).into_bytes();
        }
    };
    edit("[Content_Types].xml", &|s| s.replacen("</Types>", &format!("{}</Types>", types), 1));
    edit("xl/_rels/workbook.xml.rels", &|s| s.replacen("</Relationships>", &format!("{}</Relationships>", book_rels), 1));
    let mut book = String::new();
    if !of_pivots.is_empty() {
        let _ = write!(book, "<ext uri=\"{{BBE1A952-AA13-448e-AADC-164F8A28A991}}\" xmlns:x14=\"{}\"><x14:slicerCaches>{}</x14:slicerCaches></ext>", X14, of_pivots);
    }
    if !of_tables.is_empty() {
        let _ = write!(book, "<ext uri=\"{{46BE6895-7355-4a93-B00E-2C351335B9C9}}\" xmlns:x15=\"{}\"><x15:slicerCaches xmlns:x14=\"{}\">{}</x15:slicerCaches></ext>", X15, X14, of_tables);
    }
    if !of_dates.is_empty() {
        let _ = write!(book, "<ext uri=\"{{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}}\" xmlns:x15=\"{}\"><x15:timelineCacheRefs>{}</x15:timelineCacheRefs></ext>", X15, of_dates);
    }
    edit("xl/workbook.xml", &|s| {
        let s = if s.contains("</definedNames>") {
            s.replacen("</definedNames>", &format!("{}</definedNames>", names), 1)
        } else {
            let after = if s.contains("</externalReferences>") { "</externalReferences>" } else { "</sheets>" };
            s.replacen(after, &format!("{}<definedNames>{}</definedNames>", after, names), 1)
        };
        let s = if s.contains("xmlns:r=") { s } else { s.replacen("<workbook ", "<workbook xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" ", 1) };
        extend(s, "workbook", &book)
    });
    edit("xl/styles.xml", &|s| {
        if s.contains("slicerStyles") {
            return s;
        }
        extend(s, "styleSheet", &format!("<ext uri=\"{{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}}\" xmlns:x14=\"{}\"><x14:slicerStyles defaultSlicerStyle=\"SlicerStyleLight1\"/></ext><ext uri=\"{{9260A510-F301-46a8-8635-F512D64BE5F5}}\" xmlns:x15=\"{}\"><x15:timelineStyles defaultTimelineStyle=\"TimeSlicerStyleLight1\"/></ext>", X14, X15))
    });
}

/// The part that says what a slicer filters; None when there's nothing in the file it could.
fn cache_xml(wb: &Workbook, s: &Slicer, name: &str, table: Option<(usize, usize)>, placed: &[Placed], tab: &dyn Fn(usize) -> String) -> Option<String> {
    let root = |ns: &str, tag: &str, field: &str, body: String| {
        let own = if ns == X15 { format!(" xmlns:x15=\"{}\"", X15) } else { String::new() };
        format!("{}<{} xmlns=\"{}\" xmlns:mc=\"{}\" mc:Ignorable=\"x\" xmlns:x=\"{}\"{} name=\"{}\" sourceName=\"{}\">{}</{}>", HEAD, tag, ns, MC, X, own, esc(name), name_attr(field), body, tag)
    };
    let hide = if s.empty == Empty::Hidden { format!("<x:ext uri=\"{{470722E0-AACD-4C17-9CDC-17EF765DBC7E}}\" xmlns:x15=\"{}\"><x15:slicerCacheHideItemsWithNoData/></x:ext>", X15) } else { String::new() };
    let how = format!("{}{}", if s.desc { " sortOrder=\"descending\"" } else { "" }, match s.empty {
        Empty::Same => " crossFilter=\"none\"",
        Empty::Pale => " crossFilter=\"showItemsWithNoData\"",
        _ => "",
    });
    if let Some((t, c)) = table {
        let (si, ti, ci) = table_of(wb, &s.cache)?;
        let field = &wb.sheets[si].tables[ti].columns[ci].name;
        return Some(root(X14, "slicerCacheDefinition", field, format!("<extLst><x:ext uri=\"{{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}}\" xmlns:x15=\"{}\"><x15:tableSlicerCache tableId=\"{}\" column=\"{}\"{}/></x:ext>{}</extLst>", X15, t, c, how, hide)));
    }
    let reports = |of: &[&Placed]| -> String { of.iter().map(|p| format!("<pivotTable tabId=\"{}\" name=\"{}\"/>", tab(p.si), name_attr(&p.name))).collect() };
    if let Some(k) = &s.kept {
        // as it was, but for where the reports are now and their numbers
        let of: Vec<&Placed> = placed.iter().filter(|p| p.kept.contains(&s.cache)).collect();
        let first = of.first()?;
        let of: Vec<&Placed> = of.iter().filter(|p| p.cache == first.cache).copied().collect();
        let list = cached_re(r"(?s)(<(?:\w+:)?pivotTables>).*?(</(?:\w+:)?pivotTables>)").unwrap();
        let pre = cached_re(r"<(\w+:)pivotTables>").unwrap().captures(&k.xml).map(|c| c[1].to_string()).unwrap_or_default();
        let x = list.replace(&k.xml, |c: &regex::Captures| format!("{}{}{}", &c[1], reports(&of).replace("<pivotTable ", &format!("<{}pivotTable ", pre)), &c[2])).to_string();
        let x = cached_re(r#"pivotCacheId="\d+""#).unwrap().replace_all(&x, format!("pivotCacheId=\"{}\"", first.cache).as_str()).to_string();
        let x = cached_re(r#"\s(?:filterId|filterTabId|filterPivotName)="[^"]*""#).unwrap().replace_all(&x, "").to_string();
        let own = cached_re(r#"(CacheDefinition\s(?:[^>]*?\s)?name=)"[^"]*""#).unwrap();
        return Some(own.replace(&x, |c: &regex::Captures| format!("{}\"{}\"", &c[1], esc(name))).to_string());
    }
    let of: Vec<(&Placed, &super::xlsx_pivots::WrittenSlice)> = placed.iter().filter_map(|p| Some((p, p.slices.iter().find(|x| x.cache == s.cache)?))).collect();
    let (first, slice) = of.first().copied()?;
    let list = format!("<pivotTables>{}</pivotTables>", reports(&of.iter().map(|x| x.0).collect::<Vec<_>>()));
    if s.dates.is_some() {
        let v = crate::slicer::view(wb, s, &mut Default::default());
        let bounds = if v.bounds.1 > v.bounds.0 { v.bounds } else { (36526.0, 36892.0) };
        let chosen = v.range.map(|r| format!("<selection startDate=\"{}\" endDate=\"{}\"/>", iso(r.0), iso(r.1))).unwrap_or_default();
        return Some(root(X15, "timelineCacheDefinition", &slice.field, format!("{}<state minimalRefreshVersion=\"6\" lastRefreshVersion=\"6\" pivotCacheId=\"{}\" filterType=\"{}\">{}<bounds startDate=\"{}\" endDate=\"{}\"/></state>", list, first.cache, if v.range.is_some() { "dateBetween" } else { "unknown" }, chosen, iso(bounds.0), iso(bounds.1))));
    }
    let ext = if hide.is_empty() { hide } else { format!("<extLst>{}</extLst>", hide) };
    Some(root(X14, "slicerCacheDefinition", &slice.field, format!("{}<data><tabular pivotCacheId=\"{}\"{}><items count=\"{}\">{}</items></tabular></data>{}", list, first.cache, how, slice.count, slice.items, ext)))
}

fn view_xml(wb: &Workbook, s: &Slicer, cache: &str) -> String {
    let mut o = format!("<{} name=\"{}\" cache=\"{}\" caption=\"{}\"", if s.dates.is_some() { "timeline" } else { "slicer" }, name_attr(&s.name), esc(cache), name_attr(&s.caption));
    if let Some(t) = &s.dates {
        for (on, a) in [(s.header, "showHeader"), (t.label, "showSelectionLabel"), (t.levels, "showTimeLevel"), (t.bar, "showHorizontalScrollbar")] {
            if !on {
                let _ = write!(o, " {}=\"0\"", a);
            }
        }
        // what's chosen was chosen in years, or months, or whatever it's made of
        let by = crate::slicer::chosen_dates(wb, &s.cache).map_or(t.level, |r| level_of(r, t.level));
        let _ = write!(o, " level=\"{}\" selectionLevel=\"{}\"", t.level, by);
        if t.from >= 61.0 {
            let _ = write!(o, " scrollPosition=\"{}\"", iso(t.from));
        }
        if s.style != "TimeSlicerStyleLight1" {
            let _ = write!(o, " style=\"{}\"", esc(&s.style));
        }
        return o + "/>";
    }
    if s.start > 0 {
        let _ = write!(o, " startItem=\"{}\"", s.start * s.columns as usize);
    }
    if s.columns > 1 {
        let _ = write!(o, " columnCount=\"{}\"", s.columns);
    }
    if !s.header {
        o.push_str(" showCaption=\"0\"");
    }
    if s.style != "SlicerStyleLight1" {
        let _ = write!(o, " style=\"{}\"", esc(&s.style));
    }
    if s.locked {
        o.push_str(" lockedPosition=\"1\"");
    }
    let _ = write!(o, " rowHeight=\"{}\"/>", (s.item_h * EMU).round() as i64);
    o
}

/// Puts frames for them in the sheet's drawing, which it may not have yet.
fn draw(parts: &mut Parts, file: &str, sh: &Sheet, list: &[(&Slicer, u8)], types: &mut String) {
    let xml = parts.iter().find(|p| p.0 == file).map(|p| String::from_utf8_lossy(&p.1).to_string()).unwrap_or_default();
    let (dir, f) = file.rsplit_once('/').unwrap_or(("xl", file));
    let rels = parts.iter().find(|p| p.0 == format!("{}/_rels/{}.rels", dir, f)).map(|p| String::from_utf8_lossy(&p.1).to_string()).unwrap_or_default();
    let there = cached_re(r"<drawing\s[^>]*>").unwrap().find(&xml).and_then(|m| super::xlsx_charts::attr(m.as_str(), "id")).and_then(|id| {
        let r = cached_re(r"<Relationship\s[^>]*>").unwrap();
        r.find_iter(&rels).find(|m| super::xlsx_charts::attr(m.as_str(), "Id").as_ref() == Some(&id)).and_then(|m| super::xlsx_charts::attr(m.as_str(), "Target"))
    });
    let part = match there {
        Some(t) => format!("xl/{}", t.trim_start_matches("../").trim_start_matches("/xl/")),
        None => {
            let n = (1..).find(|n| !parts.iter().any(|p| p.0 == format!("xl/drawings/drawing{}.xml", n))).unwrap_or(1);
            let part = format!("xl/drawings/drawing{}.xml", n);
            parts.push((part.clone(), format!("{}<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"></xdr:wsDr>", HEAD).into_bytes()));
            let _ = write!(types, "<Override PartName=\"/{}\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>", part);
            edit_sheet(parts, file, "drawing", &format!("<drawing r:id=\"rIdDrawing{}\"/>", n), &format!("<Relationship Id=\"rIdDrawing{0}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing{0}.xml\"/>", n));
            part
        }
    };
    let Some(p) = parts.iter_mut().find(|p| p.0 == part) else { return };
    let old = String::from_utf8_lossy(&p.1).to_string();
    let mut id = cached_re(r#"<xdr:cNvPr\s[^>]*?\bid="(\d+)""#).unwrap().captures_iter(&old).filter_map(|c| c[1].parse::<u32>().ok()).max().unwrap_or(1);
    let (across, down) = (|c: u32| sh.col_width(c), |r: u32| sh.row_height(r));
    let mut o = String::new();
    for (s, kind) in list {
        id += 1;
        let from = (beyond(&across, s.col, s.dx, 0.0, crate::address::MAX_COLS), beyond(&down, s.row, s.dy, 0.0, crate::address::MAX_ROWS));
        let to = (beyond(&across, s.col, s.dx, s.w, crate::address::MAX_COLS), beyond(&down, s.row, s.dy, s.h, crate::address::MAX_ROWS));
        let mark = |t: &str, m: &((u32, i64), (u32, i64))| format!("<xdr:{0}><xdr:col>{1}</xdr:col><xdr:colOff>{2}</xdr:colOff><xdr:row>{3}</xdr:row><xdr:rowOff>{4}</xdr:rowOff></xdr:{0}>", t, m.0.0, m.0.1, m.1.0, m.1.1);
        let (x, y) = ((0..s.col).map(across).sum::<f32>() + s.dx, (0..s.row).map(down).sum::<f32>() + s.dy);
        let (needs, ns) = match kind {
            0 => ("a14", "http://schemas.microsoft.com/office/drawing/2010/main"),
            1 => ("sle15", "http://schemas.microsoft.com/office/drawing/2012/slicer"),
            _ => ("tsle", "http://schemas.microsoft.com/office/drawing/2012/timeslicer"),
        };
        let name = name_attr(&s.name);
        let data = if *kind == 2 { format!("<a:graphicData uri=\"{0}\"><tsle:timeslicer xmlns:tsle=\"{0}\" name=\"{1}\"/></a:graphicData>", ns, name) } else { format!("<a:graphicData uri=\"http://schemas.microsoft.com/office/drawing/2010/slicer\"><sle:slicer xmlns:sle=\"http://schemas.microsoft.com/office/drawing/2010/slicer\" name=\"{}\"/></a:graphicData>", name) };
        let says = match kind {
            0 => "This shape represents a slicer. Slicers can be used in Excel 2010 or later.",
            1 => "This shape represents a table slicer. Table slicers can be used in Excel 2013 or later.",
            _ => "This shape represents a timeline. Timelines can be used in Excel 2013 or later.",
        };
        let emu = |v: f32| (v * EMU).round() as i64;
        let _ = write!(
            o,
            "<xdr:twoCellAnchor editAs=\"{}\">{}{}<mc:AlternateContent xmlns:mc=\"{}\"><mc:Choice xmlns:{}=\"{}\" Requires=\"{}\"><xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{}\" name=\"{}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic>{}</a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"0\" name=\"\"/><xdr:cNvSpPr><a:spLocks noTextEdit=\"1\"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val=\"white\"/></a:solidFill><a:ln w=\"1\"><a:solidFill><a:prstClr val=\"green\"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\"/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-GB\" sz=\"1100\"/><a:t>{}</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>",
            if *kind == 1 { "absolute" } else { "oneCell" },
            mark("from", &from),
            mark("to", &to),
            MC,
            needs,
            ns,
            needs,
            id,
            name,
            data,
            emu(x),
            emu(y),
            emu(s.w),
            emu(s.h),
            says
        );
    }
    let at = old.rfind("</xdr:wsDr>").unwrap_or(old.len());
    p.1 = format!("{}{}{}", &old[..at], o, &old[at..]).into_bytes();
}
