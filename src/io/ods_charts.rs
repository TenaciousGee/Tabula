//! Charts in .ods files: each is a small document of its own inside the file, "Object 1" and so on.

use super::ods::{esc, odf_address};
use super::ods_read::{odf_ranges, px};
use super::xlsx_styles::{Node, parse_xml};
use crate::chart::*;
use crate::workbook::Workbook;
use std::collections::HashMap;
use std::fmt::Write;

const NS: &str = r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" xmlns:chartooo="http://openoffice.org/2010/chart" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" xmlns:tabula="urn:tabula:format:1.0" office:version="1.3""#;

/// Sizes and colours Tabula draws with when nothing else is chosen (as in chart.rs).
const TEXT: u32 = 0x595959;
const LINE: u32 = 0xD9D9D9;
const TITLE_SIZE: f32 = 14.0;
const TEXT_SIZE: f32 = 9.0;
const LABEL_SIZE: f32 = 8.0;

fn hex(c: u32) -> String {
    format!("#{:06x}", c & 0xFFFFFF)
}

fn cm(px: f32) -> String {
    format!("{:.3}cm", px * 2.54 / 96.0)
}

fn pt(v: f32) -> String {
    format!("{:.3}cm", v * 2.54 / 72.0)
}

// ---------------------------------------------------------------------------
// Writing
// ---------------------------------------------------------------------------

#[derive(Default)]
struct Styles {
    xml: String,
    n: usize,
    data: usize,
}

impl Styles {
    /// A new style from the attributes of its parts; its name.
    fn add(&mut self, chart: &str, graphic: &str, text: &str, fmt: Option<&str>) -> String {
        self.n += 1;
        let data = fmt.and_then(|f| {
            self.data += 1;
            let n = format!("N{}", 100 + self.data);
            let x = super::odf_format::style_xml(&n, f)?;
            self.xml.push_str(&x);
            Some(format!(" style:data-style-name=\"{}\"", n))
        });
        let name = format!("ch{}", self.n);
        let _ = write!(self.xml, "<style:style style:name=\"{}\" style:family=\"chart\"{}>", name, data.unwrap_or_default());
        for (el, a) in [("chart", chart), ("graphic", graphic), ("text", text)] {
            if !a.is_empty() {
                let _ = write!(self.xml, "<style:{}-properties {}/>", el, a);
            }
        }
        self.xml.push_str("</style:style>");
        name
    }
}

fn text_attrs(f: &TextFmt, size: f32, bold: bool) -> String {
    let size = f.size.unwrap_or(size);
    let weight = if f.bold.unwrap_or(bold) { "bold" } else { "normal" };
    format!("fo:color=\"{}\" fo:font-size=\"{1}pt\" style:font-size-asian=\"{1}pt\" style:font-size-complex=\"{1}pt\" fo:font-weight=\"{2}\"", hex(f.color.unwrap_or(TEXT)), size, weight)
}

/// "'My sheet'.A1:'My sheet'.A9", the form charts use even for one cell.
fn address(r: &DataRef) -> String {
    let a = odf_address(&r.sheet, &r.range);
    esc(&if a.contains(':') && r.range.rows() * r.range.cols() > 1 { a } else { format!("{0}:{0}", a) })
}

fn class(k: ChartKind) -> &'static str {
    match k {
        ChartKind::Column | ChartKind::Bar => "chart:bar",
        ChartKind::Line => "chart:line",
        ChartKind::Pie => "chart:circle",
        ChartKind::Doughnut => "chart:ring",
        ChartKind::Area => "chart:area",
        ChartKind::Scatter => "chart:scatter",
    }
}

/// The content.xml of a chart's own document.
fn document(wb: &Workbook, ch: &Chart) -> String {
    let data = resolve(wb, ch);
    let mut st = Styles::default();
    let mut b = String::new();
    let round = ch.kind.is_round();
    let scatter = ch.kind == ChartKind::Scatter;
    let lines = matches!(ch.kind, ChartKind::Line | ChartKind::Scatter);

    let border = if ch.no_border { "draw:stroke=\"none\"".to_string() } else { format!("draw:stroke=\"solid\" svg:stroke-width=\"0.026cm\" svg:stroke-color=\"{}\"", hex(ch.area_border.unwrap_or(LINE))) };
    let area = st.add("", &format!("{} draw:fill=\"solid\" draw:fill-color=\"{}\"", border, hex(ch.area_fill.unwrap_or(0xFFFFFF))), "", None);
    let _ = write!(b, "<chart:chart svg:width=\"{}\" svg:height=\"{}\" xlink:href=\"..\" xlink:type=\"simple\" chart:class=\"{}\" chart:style-name=\"{}\" tabula:style=\"{}\" tabula:by-rows=\"{}\">", cm(ch.w), cm(ch.h), class(ch.kind), area, ch.style, ch.by_rows);

    let title = if ch.show_title { title_text(ch, &data) } else { String::new() };
    if !title.is_empty() {
        let s = st.add("chart:auto-position=\"true\"", "", &text_attrs(&ch.title_fmt, TITLE_SIZE, false), None);
        let _ = write!(b, "<chart:title chart:style-name=\"{}\"{}>{}</chart:title>", s, if ch.auto_title { " tabula:automatic=\"true\"" } else { "" }, super::ods::paragraphs(&title));
    }
    if ch.legend != LegendPos::None {
        let (pos, wide) = match ch.legend {
            LegendPos::Left => ("start", "high"),
            LegendPos::Top => ("top", "wide"),
            LegendPos::Bottom => ("bottom", "wide"),
            _ => ("end", "high"),
        };
        let s = st.add("chart:auto-position=\"true\"", "draw:stroke=\"none\" draw:fill=\"none\"", &text_attrs(&ch.legend_fmt, TEXT_SIZE, false), None);
        let _ = write!(b, "<chart:legend chart:legend-position=\"{}\" style:legend-expansion=\"{}\" chart:style-name=\"{}\"/>", pos, wide, s);
    }

    let mut p = format!(
        "chart:include-hidden-cells=\"{}\" chart:auto-position=\"true\" chart:auto-size=\"true\" chart:treat-empty-cells=\"{}\"",
        ch.show_hidden,
        match ch.blanks {
            Blanks::Gap => "leave-gap",
            Blanks::Zero => "use-zero",
            Blanks::Span => "ignore",
        }
    );
    match ch.grouping {
        Grouping::Stacked if ch.kind.supports_grouping() => p.push_str(" chart:stacked=\"true\""),
        Grouping::Percent if ch.kind.supports_grouping() => p.push_str(" chart:percentage=\"true\""),
        _ => {}
    }
    if ch.kind == ChartKind::Bar {
        p.push_str(" chart:vertical=\"true\"");
    }
    // (LibreOffice has smoothing for a chart as a whole)
    if lines && ch.series.iter().any(|s| s.fmt.smooth == Some(true)) {
        p.push_str(" chart:interpolation=\"cubic-spline\"");
    }
    let plot = st.add(&p, "", "", None);
    let refs: Vec<String> = ch.series.iter().flat_map(|s| [&s.cats, &s.name_ref, &s.vals]).flatten().map(address).collect();
    let mut uniq: Vec<&String> = vec![];
    for r in &refs {
        if !uniq.contains(&r) {
            uniq.push(r);
        }
    }
    let hidden = if ch.hidden_cats.is_empty() { String::new() } else { format!(" tabula:hidden-categories=\"{}\"", ch.hidden_cats.iter().map(|i| i.to_string()).collect::<Vec<_>>().join(" ")) };
    let _ = write!(b, "<chart:plot-area chart:style-name=\"{}\" table:cell-range-address=\"{}\" chart:data-source-has-labels=\"both\" tabula:markers=\"{}\"{}>", plot, uniq.iter().map(|s| s.as_str()).collect::<Vec<_>>().join(" "), ch.markers, hidden);

    // the axes. A bar chart's are named by what they show, not by where they are
    let (x_title, y_title) = if ch.kind == ChartKind::Bar { (&ch.y_title, &ch.x_title) } else { (&ch.x_title, &ch.y_title) };
    let grid = st.add("", &format!("draw:stroke=\"solid\" svg:stroke-width=\"0.026cm\" svg:stroke-color=\"{}\"", hex(LINE)), "", None);
    for (dim, f, title, numeric) in [("x", &ch.cat_axis, x_title, scatter), ("y", &ch.val_axis, y_title, true)] {
        let mut p = format!("chart:display-label=\"true\" chart:logarithmic=\"false\" chart:link-data-style-to-source=\"{}\" chart:visible=\"{}\" chart:axis-position=\"0\" chart:reverse-direction=\"{}\"", f.num_fmt.is_empty(), !f.hidden && !round, round && dim == "y");
        if numeric {
            for (n, v) in [("minimum", f.min), ("maximum", f.max), ("interval-major", f.major)] {
                if let Some(v) = v {
                    let _ = write!(p, " chart:{}=\"{}\"", n, v);
                }
            }
        }
        if dim == "y" && matches!(ch.kind, ChartKind::Column | ChartKind::Bar) {
            let _ = write!(p, " chart:gap-width=\"100\" chart:overlap=\"{}\"", if ch.grouping == Grouping::Clustered { 0 } else { 100 });
        }
        let s = st.add(&p, &format!("draw:stroke=\"solid\" svg:stroke-width=\"0.026cm\" svg:stroke-color=\"{}\"", hex(0xBFBFBF)), &text_attrs(&f.text, TEXT_SIZE, false), Some(f.num_fmt.as_str()).filter(|f| !f.is_empty()));
        let _ = write!(b, "<chart:axis chart:dimension=\"{0}\" chart:name=\"primary-{0}\" chart:style-name=\"{1}\"{2}>", dim, s, if dim == "x" && !scatter { " chartooo:axis-type=\"text\"" } else { "" });
        if !title.is_empty() && !round {
            let sideways = (dim == "y") != (ch.kind == ChartKind::Bar);
            let s = st.add(&format!("chart:auto-position=\"true\" style:rotation-angle=\"{}\"", if sideways { 90 } else { 0 }), "", &text_attrs(&TextFmt::default(), TEXT_SIZE, true), None);
            let _ = write!(b, "<chart:title chart:style-name=\"{}\">{}</chart:title>", s, super::ods::paragraphs(title));
        }
        if dim == "x" && !scatter {
            if let Some(c) = ch.series.iter().find_map(|s| s.cats.as_ref()) {
                let _ = write!(b, "<chart:categories table:cell-range-address=\"{}\"/>", address(c));
            }
        }
        if ch.gridlines && !round && (dim == "y") {
            let _ = write!(b, "<chart:grid chart:style-name=\"{}\" chart:class=\"major\"/>", grid);
        }
        b.push_str("</chart:axis>");
    }

    for (i, s) in ch.series.iter().enumerate() {
        let Some(vals) = &s.vals else { continue };
        let mut p = String::from("chart:link-data-style-to-source=\"true\"");
        if s.fmt.labels.unwrap_or(ch.data_labels) {
            let _ = write!(p, " chart:data-label-number=\"{}\" chart:data-label-text=\"false\" chart:data-label-symbol=\"false\"", if round { "percentage" } else { "value" });
        }
        let g = if lines {
            if (scatter && !s.fmt.joined) || s.fmt.markers.unwrap_or(ch.markers) {
                p.push_str(" chart:symbol-type=\"named-symbol\" chart:symbol-name=\"circle\" chart:symbol-width=\"0.18cm\" chart:symbol-height=\"0.18cm\"");
            } else {
                p.push_str(" chart:symbol-type=\"none\"");
            }
            if s.fmt.smooth == Some(true) {
                p.push_str(" chart:interpolation=\"cubic-spline\"");
            }
            format!("draw:stroke=\"{}\" svg:stroke-width=\"{}\" svg:stroke-color=\"{}\" draw:fill=\"solid\" draw:fill-color=\"{}\"", if scatter && !s.fmt.joined { "none" } else { "solid" }, pt(s.fmt.width.unwrap_or(2.25)), hex(line_of(ch, i)), hex(fill_of(ch, i)))
        } else {
            let line = match s.fmt.line {
                Some(c) => format!("draw:stroke=\"solid\" svg:stroke-width=\"{}\" svg:stroke-color=\"{}\"", pt(s.fmt.width.unwrap_or(0.75)), hex(c)),
                None if round => "draw:stroke=\"solid\" svg:stroke-width=\"0.026cm\" svg:stroke-color=\"#ffffff\"".to_string(),
                None => "draw:stroke=\"none\"".to_string(),
            };
            format!("{} draw:fill=\"solid\" draw:fill-color=\"{}\"", line, hex(fill_of(ch, i)))
        };
        let style = st.add(&p, &g, &text_attrs(&ch.labels_fmt, LABEL_SIZE, false), None);
        let name = match &s.name_ref {
            Some(r) => format!(" chart:label-cell-address=\"{}\"", address(r)),
            None if !s.name_text.is_empty() => format!(" loext:label-string=\"&quot;{}&quot;\"", esc(&s.name_text)),
            None => String::new(),
        };
        let _ = write!(b, "<chart:series chart:style-name=\"{}\" chart:values-cell-range-address=\"{}\"{} chart:class=\"{}\"{}>", style, address(vals), name, if round { "chart:circle" } else { class(ch.kind) }, if s.fmt.hidden { " tabula:hidden=\"true\"" } else { "" });
        if let Some(c) = s.cats.as_ref().filter(|_| scatter) {
            let _ = write!(b, "<chart:domain table:cell-range-address=\"{}\"/>", address(c));
        }
        let n = data.get(i).map(|d| d.vals.len()).unwrap_or(0);
        if n > 0 && (round || !s.fmt.points.is_empty()) {
            for j in 0..n {
                let own = round || s.fmt.point(j).is_some();
                if own {
                    let ps = st.add("", &format!("draw:fill=\"solid\" draw:fill-color=\"{}\"", hex(point_color(ch, i, j))), "", None);
                    let _ = write!(b, "<chart:data-point chart:style-name=\"{}\"/>", ps);
                } else {
                    b.push_str("<chart:data-point/>");
                }
            }
        } else if n > 0 {
            let _ = write!(b, "<chart:data-point chart:repeated=\"{}\"/>", n);
        }
        b.push_str("</chart:series>");
    }
    let wall = st.add("", &ch.plot_fill.map(|c| format!("draw:stroke=\"none\" draw:fill=\"solid\" draw:fill-color=\"{}\"", hex(c))).unwrap_or_else(|| "draw:stroke=\"none\" draw:fill=\"none\"".into()), "", None);
    let _ = write!(b, "<chart:wall chart:style-name=\"{}\"/></chart:plot-area>", wall);

    // the figures as they are now, for programs that don't look them up
    let n = data.iter().map(|d| d.vals.len()).max().unwrap_or(0).min(20_000);
    let text = |t: &str| format!("<table:table-cell office:value-type=\"string\"><text:p>{}</text:p></table:table-cell>", esc(t));
    let _ = write!(b, "<table:table table:name=\"local-table\"><table:table-header-columns><table:table-column/></table:table-header-columns><table:table-columns><table:table-column table:number-columns-repeated=\"{}\"/></table:table-columns><table:table-header-rows><table:table-row><table:table-cell><text:p/></table:table-cell>{}</table:table-row></table:table-header-rows><table:table-rows>", data.len().max(1), data.iter().map(|d| text(&d.name)).collect::<String>());
    for j in 0..n {
        let _ = write!(b, "<table:table-row>{}", text(data.iter().find_map(|d| d.cats.get(j)).map(|s| s.as_str()).unwrap_or("")));
        for d in &data {
            let v = d.vals.get(j).copied().flatten().map(|v| v.to_string()).unwrap_or_else(|| "NaN".into());
            let _ = write!(b, "<table:table-cell office:value-type=\"float\" office:value=\"{0}\"><text:p>{0}</text:p></table:table-cell>", v);
        }
        b.push_str("</table:table-row>");
    }
    b.push_str("</table:table-rows></table:table></chart:chart>");
    format!("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-content {}><office:automatic-styles>{}</office:automatic-styles><office:body><office:chart>{}</office:chart></office:body></office:document-content>", NS, st.xml, b)
}

/// The charts' documents, gathered as their sheets are written.
#[derive(Default)]
pub struct Objects {
    pub docs: Vec<String>,
}

impl Objects {
    /// A chart as a frame in the cell under its corner.
    pub fn frame(&mut self, wb: &Workbook, ch: &Chart) -> String {
        self.docs.push(document(wb, ch));
        let n = self.docs.len();
        let used: Vec<String> = ch.series.iter().flat_map(|s| [&s.cats, &s.name_ref, &s.vals]).flatten().map(address).collect();
        format!(
            "<draw:frame draw:z-index=\"{}\" draw:name=\"Chart {}\" draw:style-name=\"tchart\" svg:width=\"{}\" svg:height=\"{}\" svg:x=\"{}\" svg:y=\"{}\"><draw:object draw:notify-on-update-of-ranges=\"{}\" xlink:href=\"./Object {}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/></draw:frame>",
            n - 1,
            n,
            cm(ch.w),
            cm(ch.h),
            cm(ch.dx.max(0.0)),
            cm(ch.dy.max(0.0)),
            used.join(" "),
            n
        )
    }

    pub fn style(&self) -> &'static str {
        if self.docs.is_empty() { "" } else { "<style:style style:name=\"tchart\" style:family=\"graphic\"><style:graphic-properties draw:stroke=\"none\" draw:fill=\"none\"/></style:style>" }
    }

    pub fn manifest(&self) -> String {
        (1..=self.docs.len())
            .map(|n| format!("<manifest:file-entry manifest:full-path=\"Object {0}/content.xml\" manifest:media-type=\"text/xml\"/><manifest:file-entry manifest:full-path=\"Object {0}/styles.xml\" manifest:media-type=\"text/xml\"/><manifest:file-entry manifest:full-path=\"Object {0}/\" manifest:version=\"1.3\" manifest:media-type=\"application/vnd.oasis.opendocument.chart\"/>", n))
            .collect()
    }
}

pub fn styles_doc() -> String {
    format!("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-styles {}><office:styles/></office:document-styles>", NS)
}

/// What a chart that came from Excel has that OpenDocument (or Tabula) has no form for here.
pub fn more_than_kept(ch: &Chart) -> bool {
    let Some(o) = &ch.origin.0 else { return false };
    let kinds = regex::Regex::new(r"<c:(\w+Chart)>").unwrap();
    let mut seen: Vec<String> = kinds.captures_iter(&o.xml).map(|c| c[1].to_string()).collect();
    seen.sort();
    seen.dedup();
    seen.len() > 1 || ["<c:trendline>", "<c:errBars>", "<c:stockChart>", "<c:radarChart>", "<c:bubbleChart>", "<c:surfaceChart>", "3DChart>", "<c:ofPieChart>"].iter().any(|t| o.xml.contains(t))
}

// ---------------------------------------------------------------------------
// Reading
// ---------------------------------------------------------------------------

/// Where a sheet has an embedded document, before it's known whether it's a chart.
#[derive(Clone, Debug, Default)]
pub struct Placed {
    pub href: String,
    /// The cell it's in; None when it's placed on the sheet as a whole.
    pub cell: Option<(u32, u32)>,
    pub x: f32,
    pub y: f32,
    pub w: f32,
    pub h: f32,
}

/// A draw:frame holding a document. None for pictures and the like.
pub fn placed(frame: &Node) -> Option<Placed> {
    let o = frame.kid("object")?;
    let l = |k: &str| frame.get(k).and_then(px);
    Some(Placed { href: o.get("href")?.trim_start_matches("./").trim_end_matches('/').to_string(), cell: None, x: l("x").unwrap_or(0.0), y: l("y").unwrap_or(0.0), w: l("width").unwrap_or(480.0), h: l("height").unwrap_or(288.0) })
}

/// The texts of a chart's title and its axes' titles, in the order they come.
fn titles_in(xml: &str) -> Vec<String> {
    static RE: std::sync::LazyLock<regex::Regex> = std::sync::LazyLock::new(|| regex::Regex::new(r"(?s)<(?:\w+:)?title(?:\s[^>]*?)?(?:/>|>(.*?)</(?:\w+:)?title>)").unwrap());
    RE.captures_iter(xml).map(|c| c.get(1).map(|m| super::ods_read::para_text(m.as_str())).unwrap_or_default()).collect()
}

struct Read<'a> {
    styles: HashMap<&'a str, &'a Node>,
    data: HashMap<String, Node>,
}

impl<'a> Read<'a> {
    /// One of the parts of an element's style: "chart", "graphic" or "text" properties.
    fn part(&self, n: &Node, part: &str) -> Option<&'a Node> {
        self.styles.get(n.get("style-name")?)?.kid(&format!("{}-properties", part))
    }

    fn text(&self, n: &Node, size: f32) -> TextFmt {
        let Some(p) = self.part(n, "text") else { return TextFmt::default() };
        TextFmt {
            size: p.get("font-size").and_then(|v| v.strip_suffix("pt")).and_then(|v| v.parse::<f32>().ok()).filter(|v| (v - size).abs() > 0.01),
            bold: p.get("font-weight").map(|w| w == "bold" || w.parse::<u32>().is_ok_and(|n| n >= 600)).filter(|b| *b),
            color: p.get("color").and_then(rgb).filter(|c| *c != TEXT),
        }
    }
}

fn rgb(s: &str) -> Option<u32> {
    s.trim().strip_prefix('#').filter(|h| h.len() == 6).and_then(|h| u32::from_str_radix(h, 16).ok())
}

/// A line's (colour, width in points), or None if there isn't one.
fn stroke(g: Option<&Node>) -> Option<(Option<u32>, Option<f32>)> {
    let g = g?;
    if g.get("stroke") == Some("none") || (g.get("stroke").is_none() && g.get("stroke-color").is_none()) {
        return None;
    }
    let w = g.get("stroke-width").and_then(px).map(|p| (p * 0.75 * 4.0).round() / 4.0).filter(|w| *w > 0.0);
    Some((g.get("stroke-color").and_then(rgb), w))
}

fn fill(g: Option<&Node>) -> Option<u32> {
    g.filter(|g| g.get("fill") != Some("none")).and_then(|g| g.get("fill-color")).and_then(rgb)
}

/// A chart from its document, and whether it has something Tabula leaves out. None if it isn't a
/// chart of cells on the workbook's sheets.
pub fn read(wb: &Workbook, xml: &str, si: usize) -> Option<(Chart, bool)> {
    let doc = parse_xml(xml.as_bytes())?;
    let mut found = vec![];
    doc.find_all("chart", &mut found);
    // (office:chart holds chart:chart)
    let c = found.iter().find(|n| n.get("class").is_some())?;
    let mut autos = vec![];
    doc.find_all("automatic-styles", &mut autos);
    let mut r = Read { styles: HashMap::new(), data: HashMap::new() };
    for s in autos.iter().flat_map(|a| &a.kids) {
        let Some(n) = s.get("name") else { continue };
        if s.name == "style" {
            r.styles.insert(n, s);
        } else {
            r.data.insert(n.to_string(), s.clone());
        }
    }
    let plot = c.kid("plot-area")?;
    let pp = r.part(plot, "chart");
    let on = |k: &str| pp.is_some_and(|p| p.on(k, false));
    let mut more = false;
    let class_of = |n: &str| n.rsplit(':').next().unwrap_or("").to_string();
    let main = class_of(c.get("class").unwrap_or(""));
    let kind = match main.as_str() {
        "bar" if on("vertical") => ChartKind::Bar,
        "bar" => ChartKind::Column,
        "line" => ChartKind::Line,
        "circle" => ChartKind::Pie,
        "ring" => ChartKind::Doughnut,
        "area" => ChartKind::Area,
        "scatter" => ChartKind::Scatter,
        other => {
            more = true;
            match other {
                "bubble" => ChartKind::Scatter,
                "gantt" => ChartKind::Bar,
                "surface" | "filled-radar" => ChartKind::Area,
                _ => ChartKind::Line,
            }
        }
    };
    let round = kind.is_round();
    let lines = matches!(kind, ChartKind::Line | ChartKind::Scatter);
    more |= on("three-dimensional");
    let mut ch = Chart { kind, style: c.num("style").unwrap_or(0), by_rows: c.on("by-rows", false), ..Default::default() };
    ch.grouping = if on("percentage") {
        Grouping::Percent
    } else if on("stacked") {
        Grouping::Stacked
    } else {
        Grouping::Clustered
    };
    ch.show_hidden = pp.is_none_or(|p| p.on("include-hidden-cells", true));
    ch.blanks = match pp.and_then(|p| p.get("treat-empty-cells")) {
        Some("use-zero") => Blanks::Zero,
        Some("ignore") => Blanks::Span,
        _ => Blanks::Gap,
    };
    ch.markers = plot.on("markers", true);
    ch.hidden_cats = plot.get("hidden-categories").map(|h| h.split(' ').filter_map(|x| x.parse().ok()).collect()).unwrap_or_default();
    if let Some(p) = r.part(c, "graphic") {
        match stroke(Some(p)) {
            Some((col, _)) => ch.area_border = col.filter(|c| *c != LINE),
            None => ch.no_border = true,
        }
        ch.area_fill = fill(Some(p)).filter(|c| *c != 0xFFFFFF);
    }
    ch.plot_fill = plot.kid("wall").filter(|w| r.part(w, "graphic").is_some_and(|g| g.get("fill").is_some_and(|f| f != "none"))).and_then(|w| fill(r.part(w, "graphic")));
    ch.show_title = false;
    let mut words = titles_in(&xml[xml.find("<chart:chart").unwrap_or(0)..]).into_iter();
    if let Some(t) = c.kid("title") {
        ch.title = words.next().unwrap_or_default();
        ch.show_title = true;
        ch.auto_title = t.on("automatic", false);
        ch.title_fmt = r.text(t, TITLE_SIZE);
    }
    more |= c.kid("subtitle").is_some() || c.kid("footer").is_some();
    ch.legend = match c.kid("legend") {
        None => LegendPos::None,
        Some(l) => {
            ch.legend_fmt = r.text(l, TEXT_SIZE);
            match l.get("legend-position") {
                Some("start" | "top-start" | "bottom-start") => LegendPos::Left,
                Some("top") => LegendPos::Top,
                Some("bottom") => LegendPos::Bottom,
                _ => LegendPos::Right,
            }
        }
    };
    let cells = |a: Option<&str>| -> Option<DataRef> {
        let v = odf_ranges(a?);
        let (sheet, range) = v.first()?;
        let i = if sheet.is_empty() { si } else { wb.sheet_index(sheet)? };
        let mut g = *range;
        // several ranges that go together make one
        for (s, x) in &v[1..] {
            if s.eq_ignore_ascii_case(sheet) && ((x.c1, x.c2, x.r1) == (g.c1, g.c2, g.r2 + 1) || (x.r1, x.r2, x.c1) == (g.r1, g.r2, g.c2 + 1)) {
                (g.r2, g.c2) = (x.r2, x.c2);
            }
        }
        Some(DataRef::new(&wb.sheets[i].name, g))
    };
    ch.gridlines = false;
    let mut cats = None;
    let mut titles = [String::new(), String::new()];
    let mut had = [false; 2];
    for a in plot.all("axis") {
        let k = match a.get("dimension") {
            Some("x") => 0,
            Some("y") => 1,
            _ => {
                a.kid("title").and_then(|_| words.next());
                continue;
            }
        };
        let title = a.kid("title").and_then(|_| words.next());
        if had[k] {
            // a second axis on the other side
            more |= r.part(a, "chart").is_none_or(|p| p.on("visible", true));
            continue;
        }
        had[k] = true;
        titles[k] = title.unwrap_or_default();
        if k == 0 {
            cats = a.kid("categories").and_then(|c| cells(c.get("cell-range-address")));
        } else {
            ch.gridlines = a.all("grid").any(|g| g.get("class") != Some("minor"));
        }
        let mut f = AxisFmt { text: r.text(a, TEXT_SIZE), ..Default::default() };
        if let Some(p) = r.part(a, "chart") {
            (f.min, f.max, f.major) = (p.num("minimum"), p.num("maximum"), p.num("interval-major"));
            f.hidden = !round && !p.on("visible", true);
            if !p.on("link-data-style-to-source", true) {
                let style = a.get("style-name").and_then(|n| r.styles.get(n)).and_then(|s| s.get("data-style-name")).and_then(|n| r.data.get(n));
                f.num_fmt = style.map(|d| super::odf_format::code(d, &r.data)).filter(|c| !c.eq_ignore_ascii_case("general")).unwrap_or_default();
            }
        }
        *(if k == 0 { &mut ch.cat_axis } else { &mut ch.val_axis }) = f;
    }
    let [x, y] = titles;
    (ch.x_title, ch.y_title) = if kind == ChartKind::Bar { (y, x) } else { (x, y) };

    let smooth_all = pp.and_then(|p| p.get("interpolation")).is_some_and(|v| v.contains("spline"));
    let any_own = plot.all("series").any(|s| r.part(s, "chart").is_some_and(|p| p.get("interpolation").is_some()));
    let mut domain = None;
    for s in plot.all("series") {
        let Some(vals) = cells(s.get("values-cell-range-address")) else {
            more = true;
            continue;
        };
        let (cp, gp) = (r.part(s, "chart"), r.part(s, "graphic"));
        more |= s.get("class").is_some_and(|k| class_of(k) != main && !(round && class_of(k) == "circle"));
        more |= ["regression-curve", "error-indicator", "mean-value"].iter().any(|k| s.kid(k).is_some());
        if let Some(d) = s.kid("domain").and_then(|d| cells(d.get("cell-range-address"))) {
            domain = Some(d);
        }
        let mut f = SeriesFmt { hidden: s.on("hidden", false), ..Default::default() };
        let line = stroke(gp);
        f.fill = fill(gp);
        if lines {
            f.joined = kind == ChartKind::Scatter && line.is_some();
            // (the line round the markers, when there's none between them)
            f.line = line.and_then(|l| l.0).or_else(|| gp.and_then(|g| g.get("stroke-color")).and_then(rgb)).or(f.fill);
            f.width = line.and_then(|l| l.1).filter(|w| (w - 2.25).abs() > 0.01);
            if f.fill == f.line {
                f.fill = None;
            }
            if let Some("none") = cp.and_then(|p| p.get("symbol-type")) {
                f.markers = Some(false);
            }
            f.smooth = Some(if any_own { cp.and_then(|p| p.get("interpolation")).is_some_and(|v| v.contains("spline")) } else { smooth_all });
        } else if !(round && line.and_then(|l| l.0) == Some(0xFFFFFF)) {
            f.line = line.and_then(|l| l.0);
            f.width = line.and_then(|l| l.1).filter(|w| f.line.is_some() && (w - 0.75).abs() > 0.01);
        }
        let label = |p: Option<&Node>| p.is_some_and(|p| p.get("data-label-number").is_some_and(|v| v != "none"));
        f.labels = Some(label(cp));
        if f.labels == Some(true) {
            ch.labels_fmt = r.text(s, LABEL_SIZE);
        }
        let mut j = 0;
        for p in s.all("data-point") {
            let n: usize = p.num("repeated").unwrap_or(1);
            if let Some(col) = fill(r.part(p, "graphic")).filter(|c| n == 1 && (round || Some(*c) != f.fill)) {
                f.points.push((j, col));
            }
            j += n;
        }
        let name_ref = cells(s.get("label-cell-address"));
        let own = s.get("label-string").map(|t| t.trim_matches('"').to_string()).unwrap_or_default();
        ch.series.push(Series { name_ref, name_text: own, cats: if kind == ChartKind::Scatter { domain.clone() } else { cats.clone() }, vals: Some(vals), fmt: f });
    }
    if ch.series.is_empty() {
        return None;
    }
    // no series has markers: the chart's own setting
    if kind == ChartKind::Line && ch.series.iter().all(|s| s.fmt.markers == Some(false)) {
        ch.markers = false;
        ch.series.iter_mut().for_each(|s| s.fmt.markers = None);
    }
    super::xlsx_charts::settle(&mut ch);
    ch.source = super::xlsx_charts::infer_source(&ch);
    Some((ch, more))
}

/// Puts a chart where its frame was.
pub fn place(wb: &Workbook, si: usize, ch: &mut Chart, p: &Placed) {
    let sh = &wb.sheets[si];
    let (mut r, mut c) = p.cell.unwrap_or((0, 0));
    let (mut x, mut y) = (p.x.max(0.0), p.y.max(0.0));
    while c < 16383 && x >= sh.col_width(c) {
        x -= sh.col_width(c);
        c += 1;
    }
    while r < 1_048_575 && y >= sh.row_height(r) {
        y -= sh.row_height(r);
        r += 1;
    }
    (ch.row, ch.col, ch.dx, ch.dy) = (r, c, x, y);
    (ch.w, ch.h) = (p.w.max(60.0), p.h.max(40.0));
}
