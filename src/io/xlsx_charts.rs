//! Charts in XLSX files: writing via rust_xlsxwriter, reading by parsing the DrawingML parts.

use std::collections::HashMap;
use std::io::Read;
use std::path::Path;

use rust_xlsxwriter as xw;

use crate::address::Range;
use crate::chart::{AxisFmt, Chart, ChartKind, DataRef, Grouping, LegendPos, Series, TextFmt, fill_of, line_of, point_color};
use crate::workbook::{Sheet, Workbook};

const EMU_PER_PX: f64 = 9525.0;

fn xw_type(ch: &Chart) -> xw::ChartType {
    use xw::ChartType as T;
    let g = ch.grouping;
    match ch.kind {
        ChartKind::Column => match g { Grouping::Clustered => T::Column, Grouping::Stacked => T::ColumnStacked, Grouping::Percent => T::ColumnPercentStacked },
        ChartKind::Bar => match g { Grouping::Clustered => T::Bar, Grouping::Stacked => T::BarStacked, Grouping::Percent => T::BarPercentStacked },
        ChartKind::Line => match g { Grouping::Clustered => T::Line, Grouping::Stacked => T::LineStacked, Grouping::Percent => T::LinePercentStacked },
        ChartKind::Area => match g { Grouping::Clustered => T::Area, Grouping::Stacked => T::AreaStacked, Grouping::Percent => T::AreaPercentStacked },
        ChartKind::Pie => T::Pie,
        ChartKind::Doughnut => T::Doughnut,
        ChartKind::Scatter => T::Scatter,
    }
}

fn tuple(r: &DataRef) -> (&str, u32, u16, u32, u16) {
    (r.sheet.as_str(), r.range.r1, r.range.c1 as u16, r.range.r2, r.range.c2 as u16)
}

/// Number format of the first number in a reference (to show dates and currency as the sheet does).
fn ref_format(wb: &Workbook, r: &DataRef) -> Option<String> {
    let si = wb.sheet_index(&r.sheet)?;
    let sh = &wb.sheets[si];
    r.cells().into_iter().find(|(rr, cc)| matches!(sh.value_ref(*rr, *cc), Some(crate::value::Value::Number(_)))).map(|(rr, cc)| wb.style(sh.style_id(rr, cc)).num_fmt.clone()).filter(|f| !f.is_empty() && f != "General")
}

fn font(t: &TextFmt) -> Option<xw::ChartFont> {
    if t.size.is_none() && t.bold.is_none() && t.color.is_none() {
        return None;
    }
    let mut f = xw::ChartFont::new();
    if let Some(sz) = t.size {
        f.set_size(sz as f64);
    }
    if t.bold == Some(true) {
        f.set_bold();
    }
    if let Some(c) = t.color {
        f.set_color(xw::Color::RGB(c));
    }
    Some(f)
}

fn axis(ax: &mut xw::ChartAxis, f: &AxisFmt, numeric: bool) {
    if numeric {
        if let Some(v) = f.min {
            ax.set_min(v);
        }
        if let Some(v) = f.max {
            ax.set_max(v);
        }
        if let Some(v) = f.major {
            ax.set_major_unit(v);
        }
    }
    if !f.num_fmt.is_empty() {
        ax.set_num_format(f.num_fmt.as_str());
    }
    if let Some(ft) = font(&f.text) {
        ax.set_font(&ft);
    }
    if f.hidden {
        ax.set_hidden(true);
    }
}

/// Where each saved chart went: rust_xlsxwriter numbers chart parts sheet by sheet, and
/// within a sheet in order of position.
#[derive(Default)]
pub struct ChartPlan {
    /// (sheet, position key, chart index on the sheet), in the order the charts were written
    pub written: Vec<(usize, (u32, u16, u32, u32), usize)>,
}

impl ChartPlan {
    /// Chart part name -> (sheet, chart index).
    fn parts(&self, nsheets: usize) -> Vec<(String, usize, usize)> {
        let mut out = Vec::new();
        let mut id = 1;
        for si in 0..nsheets {
            let mut on: Vec<&(usize, (u32, u16, u32, u32), usize)> = self.written.iter().filter(|w| w.0 == si).collect();
            on.sort_by_key(|w| w.1);
            // two charts at exactly the same spot: rust_xlsxwriter keeps the last one
            on.dedup_by_key(|w| w.1);
            for w in on {
                out.push((format!("xl/charts/chart{}.xml", id), si, w.2));
                id += 1;
            }
        }
        out
    }
}

/// Add a sheet's charts to a rust_xlsxwriter worksheet.
pub fn write_charts(ws: &mut xw::Worksheet, sh: &Sheet, wb: &Workbook, si_sheet: usize, plan: &mut ChartPlan) -> Vec<String> {
    let mut warnings = vec![];
    for (ci, ch) in sh.charts.iter().enumerate() {
        let mut c = xw::Chart::new(xw_type(ch));
        if ch.show_hidden {
            c.show_hidden_data();
        }
        match ch.blanks {
            crate::chart::Blanks::Gap => {}
            crate::chart::Blanks::Zero => {
                c.show_empty_cells_as(xw::ChartEmptyCells::Zero);
            }
            crate::chart::Blanks::Span => {
                c.show_empty_cells_as(xw::ChartEmptyCells::Connected);
            }
        }
        let line_kind = matches!(ch.kind, ChartKind::Line | ChartKind::Scatter);
        for (si, s) in ch.series.iter().enumerate() {
            let Some(vals) = &s.vals else { continue };
            let ser = c.add_series();
            ser.set_values(tuple(vals));
            if let Some(cats) = &s.cats {
                ser.set_categories(tuple(cats));
            }
            match &s.name_ref {
                Some(n) => {
                    ser.set_name((n.sheet.as_str(), n.range.r1, n.range.c1 as u16));
                }
                None => {
                    ser.set_name(s.name_text.as_str());
                }
            }
            let width = s.fmt.width.map(|w| w as f64);
            if ch.kind.is_round() {
                let n = vals.range.rows().max(vals.range.cols()) as usize;
                let colours: Vec<xw::Color> = (0..n).map(|j| xw::Color::RGB(point_color(ch, si, j))).collect();
                ser.set_point_colors(&colours);
            } else if line_kind {
                let lc = xw::Color::RGB(line_of(ch, si));
                let mc = xw::Color::RGB(fill_of(ch, si));
                let mut ln = xw::ChartLine::new();
                ln.set_color(lc).set_width(width.unwrap_or(2.25));
                if ch.kind == ChartKind::Scatter && !s.fmt.joined {
                    ln.set_hidden(true);
                }
                ser.set_format(xw::ChartFormat::new().set_line(&ln));
                if s.fmt.smooth == Some(true) {
                    ser.set_smooth(true);
                }
                if (ch.kind == ChartKind::Scatter && !s.fmt.joined) || s.fmt.markers.unwrap_or(ch.markers) {
                    ser.set_marker(xw::ChartMarker::new().set_type(xw::ChartMarkerType::Circle).set_size(5).set_format(xw::ChartFormat::new().set_solid_fill(xw::ChartSolidFill::new().set_color(mc)).set_line(xw::ChartLine::new().set_color(lc))));
                } else {
                    ser.set_marker(xw::ChartMarker::new().set_none());
                }
            } else {
                let mut fmt = xw::ChartFormat::new();
                fmt.set_solid_fill(xw::ChartSolidFill::new().set_color(xw::Color::RGB(fill_of(ch, si))));
                if let Some(b) = s.fmt.line {
                    fmt.set_line(xw::ChartLine::new().set_color(xw::Color::RGB(b)).set_width(width.unwrap_or(0.75)));
                }
                ser.set_format(&mut fmt);
                if !s.fmt.points.is_empty() {
                    let n = vals.range.rows().max(vals.range.cols()) as usize;
                    let pts: Vec<xw::ChartPoint> = (0..n)
                        .map(|j| match s.fmt.point(j) {
                            Some(pc) => xw::ChartPoint::new().set_format(xw::ChartFormat::new().set_solid_fill(xw::ChartSolidFill::new().set_color(xw::Color::RGB(pc)))),
                            None => xw::ChartPoint::new(),
                        })
                        .collect();
                    ser.set_points(&pts);
                }
            }
            if s.fmt.labels.unwrap_or(ch.data_labels) {
                let mut dl = xw::ChartDataLabel::new();
                if ch.kind.is_round() {
                    dl.show_percentage();
                } else {
                    dl.show_value();
                }
                if let Some(ft) = font(&ch.labels_fmt) {
                    dl.set_font(&ft);
                }
                ser.set_data_label(&dl);
            }
        }
        // a chart kept from Excel whose data Tabula can't read still needs one series here
        // (the original replaces this placeholder when the file is finished)
        if ch.origin.0.is_some() && !ch.series.iter().any(|s| s.vals.is_some()) {
            c.add_series().set_values((sh.name.as_str(), 0, 0, 0, 0));
        }
        if ch.show_title && ch.auto_title {
            // Excel's automatic title shows the series name; only the font is stored
            if let Some(ft) = font(&ch.title_fmt) {
                c.title().set_font(&ft);
            }
        } else if ch.show_title && !ch.title.is_empty() {
            c.title().set_name(ch.title.as_str());
            if let Some(ft) = font(&ch.title_fmt) {
                c.title().set_font(&ft);
            }
        } else {
            c.title().set_hidden();
        }
        match ch.legend {
            LegendPos::None => {
                c.legend().set_hidden();
            }
            LegendPos::Right => {
                c.legend().set_position(xw::ChartLegendPosition::Right);
            }
            LegendPos::Left => {
                c.legend().set_position(xw::ChartLegendPosition::Left);
            }
            LegendPos::Top => {
                c.legend().set_position(xw::ChartLegendPosition::Top);
            }
            LegendPos::Bottom => {
                c.legend().set_position(xw::ChartLegendPosition::Bottom);
            }
        }
        if let Some(ft) = font(&ch.legend_fmt) {
            c.legend().set_font(&ft);
        }
        if !ch.kind.is_round() {
            let bar = ch.kind == ChartKind::Bar;
            let scatter = ch.kind == ChartKind::Scatter;
            // rust_xlsxwriter's x axis is always the horizontal one
            {
                let cat = if bar { c.y_axis() } else { c.x_axis() };
                axis(cat, &ch.cat_axis, scatter);
            }
            {
                let val = if bar { c.x_axis() } else { c.y_axis() };
                axis(val, &ch.val_axis, true);
                val.set_major_gridlines(ch.gridlines);
            }
            // categories that are dates: keep them in order as labels, formatted as on the sheet
            let cat_fmt = ch.series.iter().find_map(|s| s.cats.as_ref()).and_then(|r| ref_format(wb, r));
            if let (Some(f), false, true) = (cat_fmt, scatter, ch.cat_axis.num_fmt.is_empty()) {
                let cat = if bar { c.y_axis() } else { c.x_axis() };
                if crate::numfmt::is_date_format(&f) {
                    cat.set_text_axis(true);
                }
                cat.set_num_format(f.as_str());
            }
            if !ch.x_title.is_empty() {
                c.x_axis().set_name(ch.x_title.as_str());
            }
            if !ch.y_title.is_empty() {
                c.y_axis().set_name(ch.y_title.as_str());
            }
        }
        let mut area = xw::ChartFormat::new();
        area.set_solid_fill(xw::ChartSolidFill::new().set_color(xw::Color::RGB(ch.area_fill.unwrap_or(0xFFFFFF))));
        if ch.no_border {
            area.set_no_border();
        } else if let Some(b) = ch.area_border {
            area.set_line(xw::ChartLine::new().set_color(xw::Color::RGB(b)));
        }
        c.chart_area().set_format(&mut area);
        if let Some(pf) = ch.plot_fill {
            c.plot_area().set_format(xw::ChartFormat::new().set_solid_fill(xw::ChartSolidFill::new().set_color(xw::Color::RGB(pf))));
        }
        c.set_width(ch.w.round().max(50.0) as u32);
        c.set_height(ch.h.round().max(50.0) as u32);
        match ws.insert_chart_with_offset(ch.row, ch.col as u16, &c, ch.dx.max(0.0) as u32, ch.dy.max(0.0) as u32) {
            Ok(_) => plan.written.push((si_sheet, (ch.row, ch.col as u16, ch.dx.max(0.0) as u32, ch.dy.max(0.0) as u32), ci)),
            Err(e) => warnings.push(format!("Chart {} on '{}' could not be saved: {}", ci + 1, sh.name, e)),
        }
    }
    warnings
}

// ---------------------------------------------------------------------------
// Reading
// ---------------------------------------------------------------------------

pub(crate) fn read_part(z: &mut zip::ZipArchive<std::fs::File>, name: &str) -> Option<String> {
    let mut e = z.by_name(name).ok()?;
    let mut s = String::new();
    e.read_to_string(&mut s).ok()?;
    Some(s)
}

/// Some programs (openpyxl among them) write <chart> where Excel writes <c:chart>; this gives
/// elements the prefix Excel uses.
pub(super) fn prefixed(xml: String, prefix: &str, ns: &str) -> String {
    let own = format!(" xmlns=\"http://schemas.openxmlformats.org/{}\"", ns);
    // (only when the whole part is written so)
    let root = xml.find(&own).filter(|i| xml[..*i].matches('<').count() <= 2);
    if root.is_none() {
        return xml;
    }
    static TAG: std::sync::LazyLock<regex::Regex> = std::sync::LazyLock::new(|| regex::Regex::new(r"<(/?)(\w+)([\s/>])").unwrap());
    let xml = xml.replacen(&own, &own.replacen("xmlns=", &format!("xmlns:{}=", prefix), 1), 1);
    TAG.replace_all(&xml, format!("<${{1}}{}:${{2}}${{3}}", prefix)).into_owned()
}

pub(crate) fn unxml(s: &str) -> String {
    if !s.contains('&') {
        return s.to_string();
    }
    // characters by number, such as &#10; for a new line
    static NUM: std::sync::LazyLock<regex::Regex> = std::sync::LazyLock::new(|| regex::Regex::new(r"&#(?:x([0-9A-Fa-f]{1,6})|([0-9]{1,7}));").unwrap());
    let s = &NUM.replace_all(s, |c: &regex::Captures| {
        let n = match (c.get(1), c.get(2)) {
            (Some(h), _) => u32::from_str_radix(h.as_str(), 16).ok(),
            (_, Some(d)) => d.as_str().parse().ok(),
            _ => None,
        };
        match n.and_then(char::from_u32) {
            // (so that it isn't taken for the start of another one)
            Some('&') => "&amp;".to_string(),
            Some(ch) => ch.to_string(),
            None => c[0].to_string(),
        }
    });
    s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", "\"").replace("&apos;", "'").replace("&amp;", "&")
}

/// A compiled pattern, built once per thread for each pattern text.
pub(crate) fn cached_re(p: &str) -> Result<regex::Regex, regex::Error> {
    thread_local! {
        static RES: std::cell::RefCell<HashMap<String, regex::Regex>> = std::cell::RefCell::new(HashMap::new());
    }
    RES.with(|m| {
        if let Some(r) = m.borrow().get(p) {
            return Ok(r.clone());
        }
        let r = regex::Regex::new(p)?;
        m.borrow_mut().insert(p.to_string(), r.clone());
        Ok(r)
    })
}

pub(crate) fn attr(tag: &str, a: &str) -> Option<String> {
    // the pattern for each attribute name is built once (building one costs far more than using it)
    thread_local! {
        static RES: std::cell::RefCell<HashMap<String, regex::Regex>> = std::cell::RefCell::new(HashMap::new());
    }
    RES.with(|m| {
        let mut m = m.borrow_mut();
        let re = m.entry(a.to_string()).or_insert_with(|| regex::Regex::new(&format!(r#"(?:^|\s)(?:\w+:)?{}="([^"]*)""#, regex::escape(a))).unwrap());
        re.captures(tag).map(|c| unxml(&c[1]))
    })
}

/// Resolve a relationship target relative to the part that owns it.
fn resolve_target(base: &str, target: &str) -> String {
    if let Some(t) = target.strip_prefix('/') {
        return t.to_string();
    }
    let mut parts: Vec<&str> = base.split('/').collect();
    parts.pop(); // file name
    for seg in target.split('/') {
        match seg {
            ".." => {
                parts.pop();
            }
            "." | "" => {}
            s => parts.push(s),
        }
    }
    parts.join("/")
}

pub(crate) fn rels_of(z: &mut zip::ZipArchive<std::fs::File>, part: &str) -> HashMap<String, (String, String)> {
    let (dir, file) = part.rsplit_once('/').unwrap_or(("", part));
    let rels_name = if dir.is_empty() { format!("_rels/{}.rels", file) } else { format!("{}/_rels/{}.rels", dir, file) };
    let mut out = HashMap::new();
    let Some(xml) = read_part(z, &rels_name) else { return out };
    let re = regex::Regex::new(r"<(?:\w+:)?Relationship\s[^>]*>").unwrap();
    for m in re.find_iter(&xml) {
        let t = m.as_str();
        if let (Some(id), Some(target)) = (attr(t, "Id"), attr(t, "Target")) {
            let ty = attr(t, "Type").unwrap_or_default();
            out.insert(id, (resolve_target(part, &target), ty));
        }
    }
    out
}

pub(crate) fn between<'a>(s: &'a str, open: &str, close: &str) -> Option<&'a str> {
    let a = s.find(open)?;
    let rest = &s[a + open.len()..];
    let b = rest.find(close)?;
    Some(&rest[..b])
}

/// The inner XML of every `<tag ...>...</tag>` (namespace prefix included in `tag`).
pub(crate) fn elements<'a>(s: &'a str, tag: &str) -> Vec<&'a str> {
    let mut out = vec![];
    let open = format!("<{}", tag);
    let close = format!("</{}>", tag);
    let mut pos = 0;
    while let Some(i) = s[pos..].find(&open) {
        let start = pos + i;
        let after = &s[start + open.len()..];
        // make sure it's the whole tag name
        if !after.starts_with(['>', ' ', '/', '\n', '\r', '\t']) {
            pos = start + open.len();
            continue;
        }
        let Some(gt) = after.find('>') else { break };
        if after[..gt].ends_with('/') {
            out.push("");
            pos = start + open.len() + gt + 1;
            continue;
        }
        let body_start = start + open.len() + gt + 1;
        let Some(end) = s[body_start..].find(&close) else { break };
        out.push(&s[body_start..body_start + end]);
        pos = body_start + end + close.len();
    }
    out
}

pub(crate) fn val_of(s: &str, tag: &str) -> Option<String> {
    let re = regex::Regex::new(&format!(r#"<{}\s[^>]*val="([^"]*)""#, regex::escape(tag))).unwrap();
    re.captures(s).map(|c| unxml(&c[1]))
}

fn text_runs(s: &str) -> String {
    let re = regex::Regex::new(r"<a:t>([^<]*)</a:t>").unwrap();
    re.captures_iter(s).map(|c| unxml(&c[1])).collect::<Vec<_>>().join("")
}

fn ref_in(s: &str) -> Option<DataRef> {
    let f = between(s, "<c:f>", "</c:f>")?;
    DataRef::parse(&unxml(f))
}

/// `s` without any of the given elements (so a parent's own properties can be read).
fn strip(s: &str, tags: &[&str]) -> String {
    let mut out = s.to_string();
    for t in tags {
        let open = format!("<{}", t);
        let close = format!("</{}>", t);
        let mut from = 0;
        while let Some(k) = out[from..].find(&open) {
            let i = from + k;
            let after = &out[i + open.len()..];
            // a longer tag name with the same prefix (c:chart vs c:chartSpace): skip it
            if !after.starts_with(['>', ' ', '/', '\n', '\r', '\t']) {
                from = i + open.len();
                continue;
            }
            let Some(gt) = after.find('>') else { break };
            let end = if after[..gt].ends_with('/') {
                i + open.len() + gt + 1
            } else {
                match out[i..].find(&close) {
                    Some(c) => i + c + close.len(),
                    None => break,
                }
            };
            out.replace_range(i..end, "");
            from = i;
        }
    }
    out
}

fn srgb(s: &str) -> Option<u32> {
    regex::Regex::new(r#"<a:srgbClr\s+val="([0-9A-Fa-f]{6})""#).unwrap().captures(s).and_then(|c| u32::from_str_radix(&c[1], 16).ok())
}

/// Fill colour of a shape-properties block (ignoring its outline).
fn sppr_fill(sppr: &str) -> Option<u32> {
    let body = strip(sppr, &["a:ln"]);
    if body.contains("<a:solidFill") { srgb(&body) } else { None }
}

/// Outline of a shape-properties block: (colour, width in points, no line).
fn sppr_line(sppr: &str) -> (Option<u32>, Option<f32>, bool) {
    let Some(i) = sppr.find("<a:ln") else { return (None, None, false) };
    let ln = &sppr[i..];
    let tag_end = ln.find('>').unwrap_or(0);
    let w = attr(&ln[..tag_end], "w").and_then(|v| v.parse::<f32>().ok()).map(|emu| emu / 12700.0);
    let body = match ln.find("</a:ln>") {
        Some(e) => &ln[..e],
        None => &ln[..tag_end],
    };
    (srgb(body), w, body.contains("<a:noFill"))
}

/// Font size, bold and colour from the first run properties in `s`.
fn text_fmt(s: &str) -> TextFmt {
    let mut f = TextFmt::default();
    let re = regex::Regex::new(r"<a:(?:defRPr|rPr)(\s[^>]*)?(/?)>").unwrap();
    if let Some(m) = re.find(s) {
        let tag = m.as_str();
        f.size = attr(tag, "sz").and_then(|v| v.parse::<f32>().ok()).map(|v| v / 100.0);
        f.bold = attr(tag, "b").map(|v| v == "1");
        if !tag.ends_with("/>") {
            let rest = &s[m.end()..];
            let end = rest.find("</a:defRPr>").or_else(|| rest.find("</a:rPr>")).unwrap_or(0);
            f.color = srgb(&rest[..end]);
        }
    }
    f
}

fn axis_fmt(ax: &str) -> AxisFmt {
    let mut f = AxisFmt::default();
    if let Some(sc) = elements(ax, "c:scaling").into_iter().next() {
        f.min = val_of(sc, "c:min").and_then(|v| v.parse().ok());
        f.max = val_of(sc, "c:max").and_then(|v| v.parse().ok());
    }
    f.major = val_of(ax, "c:majorUnit").and_then(|v| v.parse().ok());
    if let Some(m) = regex::Regex::new(r#"<c:numFmt\s[^>]*>"#).unwrap().find(ax) {
        if attr(m.as_str(), "sourceLinked").as_deref() == Some("0") {
            f.num_fmt = attr(m.as_str(), "formatCode").unwrap_or_default();
        }
    }
    f.hidden = val_of(ax, "c:delete").as_deref() == Some("1");
    let body = strip(ax, &["c:title"]);
    if let Some(tx) = elements(&body, "c:txPr").into_iter().next() {
        f.text = text_fmt(tx);
    }
    f
}

/// Leaves out of a chart just read what's only the automatic look, spelt out.
pub(super) fn settle(ch: &mut Chart) {
    let (kind, style) = (ch.kind, ch.style);
    // colours that match the automatic ones aren't overrides
    for i in 0..ch.series.len() {
        let auto = crate::chart::series_color(ch.style, i);
        let f = &mut ch.series[i].fmt;
        if ch.kind.is_round() {
            if f.fill == Some(auto) {
                f.fill = None;
            }
            f.points.retain(|(j, c)| *c != crate::chart::series_color(style, *j));
        } else {
            if f.fill == Some(auto) {
                f.fill = None;
            }
            if matches!(kind, ChartKind::Line | ChartKind::Scatter) && f.line == Some(auto) {
                f.line = None;
            }
            if matches!(kind, ChartKind::Line | ChartKind::Scatter) && f.width.map(|w| (w - 2.25).abs() < 0.01).unwrap_or(false) {
                f.width = None;
            }
        }
    }
    // labels switched on for every series are the chart-level setting
    if !ch.series.is_empty() && ch.series.iter().all(|s| s.fmt.labels.is_some()) {
        let all = ch.series[0].fmt.labels.unwrap_or(false);
        if ch.series.iter().all(|s| s.fmt.labels == Some(all)) {
            ch.data_labels = all;
            for s in ch.series.iter_mut() {
                s.fmt.labels = None;
            }
        }
    }
}

fn parse_chart(xml: &str) -> Option<Chart> {
    // error bars and trendlines have their own <c:val>, not the series values
    let cleaned = regex::Regex::new(r"(?s)<c:(errBars|trendline)>.*?</c:(?:errBars|trendline)>").unwrap().replace_all(xml, "");
    let xml: &str = &cleaned;
    let plot = between(xml, "<c:plotArea>", "</c:plotArea>").or_else(|| between(xml, "<c:plotArea ", "</c:plotArea>"))?;
    let kinds = [
        ("c:barChart", ChartKind::Column),
        ("c:bar3DChart", ChartKind::Column),
        ("c:lineChart", ChartKind::Line),
        ("c:line3DChart", ChartKind::Line),
        ("c:pieChart", ChartKind::Pie),
        ("c:pie3DChart", ChartKind::Pie),
        ("c:ofPieChart", ChartKind::Pie),
        ("c:doughnutChart", ChartKind::Doughnut),
        ("c:areaChart", ChartKind::Area),
        ("c:area3DChart", ChartKind::Area),
        ("c:scatterChart", ChartKind::Scatter),
        // kept exactly as they were when saved; Tabula draws the nearest type it has
        ("c:stockChart", ChartKind::Line),
        ("c:radarChart", ChartKind::Line),
        ("c:bubbleChart", ChartKind::Scatter),
        ("c:surfaceChart", ChartKind::Area),
        ("c:surface3DChart", ChartKind::Area),
    ];
    // first chart type in the plot area (combo charts keep the first type)
    let (tag, mut kind, body) = kinds.iter().filter_map(|(t, k)| plot.find(&format!("<{}", t)).map(|p| (p, *t, *k))).min_by_key(|x| x.0).and_then(|(_, t, k)| elements(plot, t).into_iter().next().map(|b| (t, k, b)))?;
    let mut ch = Chart { kind, ..Default::default() };
    if kind == ChartKind::Column && val_of(body, "c:barDir").as_deref() == Some("bar") {
        kind = ChartKind::Bar;
        ch.kind = kind;
    }
    ch.grouping = match val_of(body, "c:grouping").as_deref() {
        Some("stacked") => Grouping::Stacked,
        Some("percentStacked") => Grouping::Percent,
        _ => Grouping::Clustered,
    };
    for ser in elements(body, "c:ser") {
        let name_ref = elements(ser, "c:tx").into_iter().next().and_then(ref_in);
        let name_text = elements(ser, "c:tx").into_iter().next().and_then(|t| between(t, "<c:v>", "</c:v>").map(unxml)).unwrap_or_default();
        let (cats, vals) = if kind == ChartKind::Scatter {
            (elements(ser, "c:xVal").into_iter().next().and_then(ref_in), elements(ser, "c:yVal").into_iter().next().and_then(ref_in))
        } else {
            (elements(ser, "c:cat").into_iter().next().and_then(ref_in), elements(ser, "c:val").into_iter().next().and_then(ref_in))
        };
        if kind == ChartKind::Line {
            if let Some(m) = elements(ser, "c:marker").into_iter().next() {
                if val_of(m, "c:symbol").as_deref() == Some("none") {
                    ch.markers = false;
                }
            }
        }
        // the series' own formatting (only values that differ from the automatic ones)
        let mut fmt = crate::chart::SeriesFmt { joined: kind == ChartKind::Scatter && !tag.contains("bubble") && !matches!(val_of(body, "c:scatterStyle").as_deref(), Some("marker" | "none")), ..Default::default() };
        let own = strip(ser, &["c:dPt", "c:marker", "c:dLbls", "c:tx", "c:cat", "c:val", "c:xVal", "c:yVal", "c:trendline", "c:errBars"]);
        if let Some(sp) = elements(&own, "c:spPr").into_iter().next() {
            let (lc, lw, none) = sppr_line(sp);
            fmt.joined &= !none;
            if matches!(kind, ChartKind::Line | ChartKind::Scatter) {
                fmt.line = lc;
            } else {
                fmt.fill = sppr_fill(sp);
                fmt.line = lc;
            }
            fmt.width = lw;
        }
        if matches!(kind, ChartKind::Line | ChartKind::Scatter) {
            if let Some(m) = elements(ser, "c:marker").into_iter().next() {
                if val_of(m, "c:symbol").as_deref() == Some("none") {
                    fmt.markers = Some(false);
                } else if let Some(sp) = elements(m, "c:spPr").into_iter().next() {
                    fmt.fill = sppr_fill(sp);
                }
            }
        }
        for dpt in elements(ser, "c:dPt") {
            if let (Some(idx), Some(sp)) = (val_of(dpt, "c:idx").and_then(|v| v.parse::<usize>().ok()), elements(dpt, "c:spPr").into_iter().next()) {
                if let Some(c) = sppr_fill(sp) {
                    fmt.points.push((idx, c));
                }
            }
        }
        if let Some(dl) = elements(ser, "c:dLbls").into_iter().next() {
            let on = val_of(dl, "c:showVal").as_deref() == Some("1") || val_of(dl, "c:showPercent").as_deref() == Some("1");
            fmt.labels = Some(on);
            if let Some(tx) = elements(dl, "c:txPr").into_iter().next() {
                ch.labels_fmt = text_fmt(tx);
            }
        }
        let mut fmt = fmt;
        if matches!(kind, ChartKind::Line | ChartKind::Scatter) {
            fmt.smooth = Some(val_of(ser, "c:smooth").map(|v| v == "1" || v == "true").unwrap_or(false));
        }
        ch.series.push(Series { name_ref, name_text, cats, vals, fmt });
    }
    settle(&mut ch);
    if elements(&strip(body, &["c:ser"]), "c:dLbls").iter().any(|d| val_of(d, "c:showVal").as_deref() == Some("1") || val_of(d, "c:showPercent").as_deref() == Some("1")) {
        ch.data_labels = true;
    }
    // title (outside the plot area)
    let before_plot = &xml[..xml.find("<c:plotArea").unwrap_or(xml.len())];
    let title_el = elements(before_plot, "c:title").into_iter().next();
    let deleted = val_of(xml, "c:autoTitleDeleted").as_deref() == Some("1");
    match title_el {
        Some(t) => {
            ch.title = text_runs(t);
            ch.show_title = true;
            ch.title_fmt = text_fmt(t);
            if ch.title.is_empty() {
                // a title element with no text of its own is Excel's automatic title
                ch.auto_title = true;
            }
        }
        None => {
            ch.title = String::new();
            ch.show_title = !deleted;
        }
    }
    // axes
    let cat_ax = elements(plot, "c:catAx").into_iter().next().or_else(|| elements(plot, "c:dateAx").into_iter().next());
    let val_axes = elements(plot, "c:valAx");
    let (x_ax, y_ax) = if kind == ChartKind::Scatter { (val_axes.first().copied(), val_axes.get(1).copied()) } else { (cat_ax, val_axes.first().copied()) };
    if let Some(x) = x_ax {
        if let Some(t) = elements(x, "c:title").into_iter().next() {
            ch.x_title = text_runs(t);
        }
    }
    if let Some(y) = y_ax {
        if let Some(t) = elements(y, "c:title").into_iter().next() {
            ch.y_title = text_runs(t);
        }
        ch.gridlines = y.contains("<c:majorGridlines");
    } else {
        ch.gridlines = false;
    }
    if kind == ChartKind::Bar {
        // Excel swaps the axes' roles for bar charts but writes them in the same order
        std::mem::swap(&mut ch.x_title, &mut ch.y_title);
    }
    if let Some(x) = x_ax.or(cat_ax) {
        ch.cat_axis = axis_fmt(if kind == ChartKind::Scatter { x } else { cat_ax.unwrap_or(x) });
    }
    if let Some(y) = if kind == ChartKind::Scatter { y_ax } else { val_axes.first().copied() } {
        ch.val_axis = axis_fmt(y);
    }
    if let Some(l) = elements(xml, "c:legend").into_iter().next() {
        if let Some(tx) = elements(l, "c:txPr").into_iter().next() {
            ch.legend_fmt = text_fmt(tx);
        }
    }
    // Excel's "Show data in hidden rows and columns"
    // Excel leaves <c:plotVisOnly> out altogether when hidden data is shown
    ch.show_hidden = !(xml.contains("<c:plotVisOnly val=\"1\"") || xml.contains("<c:plotVisOnly val=\"true\"") || xml.contains("<c:plotVisOnly/>"));
    // "Show empty cells as": gap (default), zero or span (connect with a line)
    ch.blanks = match regex::Regex::new(r#"<c:dispBlanksAs val="(\w+)""#).unwrap().captures(xml).map(|c| c[1].to_string()).as_deref() {
        Some("zero") => crate::chart::Blanks::Zero,
        Some("span") => crate::chart::Blanks::Span,
        _ => crate::chart::Blanks::Gap,
    };
    // chart area: the chart space's own shape properties
    let space = strip(xml, &["c:chart", "c:txPr", "c:printSettings"]);
    if let Some(sp) = elements(&space, "c:spPr").into_iter().next() {
        ch.area_fill = sppr_fill(sp).filter(|c| *c != 0xFFFFFF);
        let (lc, _, none) = sppr_line(sp);
        ch.no_border = none;
        ch.area_border = lc;
    }
    let plot_own = strip(plot, &["c:barChart", "c:bar3DChart", "c:lineChart", "c:line3DChart", "c:pieChart", "c:pie3DChart", "c:ofPieChart", "c:doughnutChart", "c:areaChart", "c:area3DChart", "c:scatterChart", "c:catAx", "c:valAx", "c:dateAx", "c:serAx", "c:layout"]);
    if let Some(sp) = elements(&plot_own, "c:spPr").into_iter().next() {
        ch.plot_fill = sppr_fill(sp);
    }
    ch.legend = match elements(xml, "c:legend").into_iter().next() {
        None => LegendPos::None,
        Some(l) => match val_of(l, "c:legendPos").as_deref() {
            Some("l") => LegendPos::Left,
            Some("t") => LegendPos::Top,
            Some("b") => LegendPos::Bottom,
            _ => LegendPos::Right,
        },
    };
    Some(ch)
}

struct Anchor {
    from: (u32, u32, f64, f64),
    to: Option<(u32, u32, f64, f64)>,
    ext: Option<(f64, f64)>,
}

pub(super) fn parse_marker(s: &str) -> Option<(u32, u32, f64, f64)> {
    let num = |t: &str| -> Option<f64> { between(s, &format!("<xdr:{}>", t), &format!("</xdr:{}>", t)).and_then(|v| v.trim().parse().ok()) };
    Some((num("col")? as u32, num("row")? as u32, num("colOff").unwrap_or(0.0) / EMU_PER_PX, num("rowOff").unwrap_or(0.0) / EMU_PER_PX))
}

/// Read every chart in an XLSX file and attach them to the matching sheets. Charts whose
/// size is given by a cell span use the sheet's column widths and row heights.
/// The name a chart takes its data from, as formulas on its sheet would write it, and its cells.
pub(super) fn name_in(wb: &Workbook, si: usize, f: &str) -> Option<(String, DataRef)> {
    let f = f.trim().trim_start_matches('=');
    if DataRef::parse(f).is_some() || f.contains(['(', ',', ':']) {
        return None;
    }
    let (on, name) = crate::names::split(f);
    // anything else in front is the workbook
    let on = on.and_then(|s| wb.sheet_index(&s));
    let (scope, _) = crate::names::find(wb, on.unwrap_or(si), name)?;
    let text = match scope {
        Some(s) => format!("{}!{}", crate::formula::parser::quote_sheet(&wb.sheets[s].name), name),
        None => name.to_string(),
    };
    let r = crate::names::cells_now(wb, si, &text)?;
    Some((text, r))
}

static F: std::sync::LazyLock<regex::Regex> = std::sync::LazyLock::new(|| regex::Regex::new(r"<c:f>([^<]*)</c:f>").unwrap());

/// Puts the names a chart uses back in place of their cells.
fn put_names(xml: String, ch: &Chart) -> String {
    if ch.named.is_empty() {
        return xml;
    }
    F.replace_all(&xml, |c: &regex::Captures| {
        let r = DataRef::parse(&unxml(&c[1]));
        match ch.named.iter().find(|n| Some(&n.1) == r.as_ref()) {
            Some((n, _)) if n.contains('!') => format!("<c:f>{}</c:f>", esc_xml(n)),
            Some((n, _)) => format!("<c:f>[0]!{}</c:f>", esc_xml(n)),
            None => c[0].to_string(),
        }
    })
    .into_owned()
}

pub fn read_charts(path: &Path, wb: &mut Workbook) {
    let Ok(f) = std::fs::File::open(path) else { return };
    let Ok(mut z) = zip::ZipArchive::new(f) else { return };
    let Some(wbxml) = read_part(&mut z, "xl/workbook.xml") else { return };
    let wb_rels = rels_of(&mut z, "xl/workbook.xml");
    let re = regex::Regex::new(r"<(?:\w+:)?sheet\s[^>]*>").unwrap();
    let sheets: Vec<(String, String)> = re.find_iter(&wbxml).filter_map(|m| Some((attr(m.as_str(), "name")?, attr(m.as_str(), "id")?))).collect();
    let ctypes = read_part(&mut z, "[Content_Types].xml").unwrap_or_default();
    for (pos, (name, rid)) in sheets.iter().cloned().enumerate() {
        let Some((sheet_part, sheet_type)) = wb_rels.get(&rid).cloned() else { continue };
        // a chart sheet becomes a sheet holding just its chart, in the same place among the tabs
        if sheet_type.ends_with("/chartsheet") {
            if let Some(i) = wb.sheet_index(&name) {
                wb.sheets[i].chartsheet = true;
            }
        }
        if sheet_type.ends_with("/chartsheet") && wb.sheet_index(&name).is_none() {
            let at = sheets[..pos].iter().filter(|(n, _)| wb.sheet_index(n).is_some()).count();
            let mut sh = crate::workbook::Sheet::new(&name);
            sh.chartsheet = true;
            wb.sheets.insert(at.min(wb.sheets.len()), sh);
            if wb.active >= at && wb.sheets.len() > 1 {
                wb.active += 1;
            }
        }
        let srels = rels_of(&mut z, &sheet_part);
        for (dpart, ty) in srels.values() {
            if !ty.ends_with("/drawing") {
                continue;
            }
            let Some(dxml) = read_part(&mut z, dpart).map(|x| prefixed(x, "xdr", "drawingml/2006/spreadsheetDrawing")) else { continue };
            let drels = rels_of(&mut z, dpart);
            let mut anchors = vec![];
            for body in elements(&dxml, "xdr:absoluteAnchor") {
                if !body.contains("<c:chart") {
                    continue;
                }
                let num = |re: &str| regex::Regex::new(re).unwrap().captures(body).map(|c| (c[1].parse::<f64>().unwrap_or(0.0) / EMU_PER_PX, c[2].parse::<f64>().unwrap_or(0.0) / EMU_PER_PX));
                let pos = num(r#"<xdr:pos\s[^>]*x="(\d+)"[^>]*y="(\d+)""#).unwrap_or((0.0, 0.0));
                let ext = num(r#"<xdr:ext\s[^>]*cx="(\d+)"[^>]*cy="(\d+)""#);
                let rid = regex::Regex::new(r#"<c:chart\s[^>]*r:id="([^"]+)""#).unwrap().captures(body).map(|c| c[1].to_string());
                if let (Some(rid), Some(si)) = (rid, wb.sheet_index(&name)) {
                    // find the cell under the top-left corner
                    let sh = &wb.sheets[si];
                    let (mut c, mut x) = (0u32, pos.0);
                    while x >= sh.col_width(c) as f64 && c < 16383 {
                        x -= sh.col_width(c) as f64;
                        c += 1;
                    }
                    let (mut r, mut y) = (0u32, pos.1);
                    while y >= sh.row_height(r) as f64 && r < 1_048_575 {
                        y -= sh.row_height(r) as f64;
                        r += 1;
                    }
                    anchors.push((Anchor { from: (c, r, x, y), to: None, ext: ext.or(Some((720.0, 450.0))) }, rid));
                }
            }
            for tag in ["xdr:twoCellAnchor", "xdr:oneCellAnchor"] {
                for body in elements(&dxml, tag) {
                    if !body.contains("<c:chart") {
                        continue;
                    }
                    let from = elements(body, "xdr:from").into_iter().next().and_then(parse_marker);
                    let to = elements(body, "xdr:to").into_iter().next().and_then(parse_marker);
                    let ext = regex::Regex::new(r#"<xdr:ext\s[^>]*cx="(\d+)"[^>]*cy="(\d+)""#).unwrap().captures(body).map(|c| (c[1].parse::<f64>().unwrap_or(0.0) / EMU_PER_PX, c[2].parse::<f64>().unwrap_or(0.0) / EMU_PER_PX));
                    let ext = ext.or_else(|| regex::Regex::new(r#"<a:ext\s[^>]*cx="(\d+)"[^>]*cy="(\d+)""#).unwrap().captures(body).map(|c| (c[1].parse::<f64>().unwrap_or(0.0) / EMU_PER_PX, c[2].parse::<f64>().unwrap_or(0.0) / EMU_PER_PX))).filter(|e| e.0 > 1.0 && e.1 > 1.0);
                    let rid = regex::Regex::new(r#"<c:chart\s[^>]*r:id="([^"]+)""#).unwrap().captures(body).map(|c| c[1].to_string());
                    if let (Some(from), Some(rid)) = (from, rid) {
                        anchors.push((Anchor { from, to, ext }, rid));
                    }
                }
            }
            let Some(si) = wb.sheet_index(&name) else { continue };
            for (a, rid) in anchors {
                let Some((cpart, _)) = drels.get(&rid).cloned() else { continue };
                let Some(cxml) = read_part(&mut z, &cpart).map(|x| prefixed(x, "c", "drawingml/2006/chart")) else { continue };
                // names in place of cells, such as [0]!Sales
                let mut named = vec![];
                let cxml = if wb.names.is_empty() && wb.sheets.iter().all(|s| s.names.is_empty()) {
                    cxml
                } else {
                    F.replace_all(&cxml, |c: &regex::Captures| match name_in(wb, si, &unxml(&c[1])) {
                        Some((n, r)) => {
                            let f = format!("<c:f>{}</c:f>", esc_xml(&r.to_formula()));
                            if !named.iter().any(|x: &(String, DataRef)| x.0 == n) {
                                named.push((n, r));
                            }
                            f
                        }
                        None => c[0].to_string(),
                    })
                    .into_owned()
                };
                let Some(mut ch) = parse_chart(&cxml) else { continue };
                ch.named = named;
                let sh = &wb.sheets[si];
                ch.col = a.from.0;
                ch.row = a.from.1;
                ch.dx = a.from.2 as f32;
                ch.dy = a.from.3 as f32;
                let (w, h) = match (a.to, a.ext) {
                    (Some(t), _) => {
                        let w: f32 = (a.from.0..t.0).map(|c| sh.col_width(c)).sum::<f32>() - a.from.2 as f32 + t.2 as f32;
                        let h: f32 = (a.from.1..t.1).map(|r| sh.row_height(r)).sum::<f32>() - a.from.3 as f32 + t.3 as f32;
                        (w, h)
                    }
                    (None, Some(e)) => (e.0 as f32, e.1 as f32),
                    _ => (480.0, 288.0),
                };
                ch.w = w.max(60.0);
                ch.h = h.max(40.0);
                // an automatic title shows the single series' name
                if ch.title.is_empty() && ch.show_title {
                    let d = crate::chart::resolve(wb, &ch);
                    if d.len() == 1 || ch.kind.is_round() && !d.is_empty() {
                        ch.title = d[0].name.clone();
                        ch.auto_title = true;
                    } else {
                        ch.show_title = false;
                    }
                }
                // remember the source block when the series form one rectangle
                ch.source = infer_source(&ch);
                // keep the original so an unchanged chart is saved back exactly as it was
                let mut seen = std::collections::HashSet::new();
                seen.insert(cpart.clone());
                let rels = orig_rels(&mut z, &cpart);
                let mut parts = Vec::new();
                for r in &rels {
                    capture_part(&mut z, &r.target, r.external, &ctypes, &mut seen, &mut parts);
                }
                ch.origin = crate::chart::Origin(Some(std::sync::Arc::new(crate::chart::ChartOrigin { xml: cxml.clone(), rels, parts, snapshot: Box::new(ch.normalized()) })));
                wb.sheets[si].charts.push(ch);
            }
        }
    }
}

/// Reconstruct the block of cells a chart's series came from, if they form one rectangle.
pub(super) fn infer_source(ch: &Chart) -> Option<DataRef> {
    let mut sheet: Option<String> = None;
    let mut bb: Option<Range> = None;
    for s in &ch.series {
        for r in [&s.name_ref, &s.cats, &s.vals].into_iter().flatten() {
            if sheet.as_ref().map(|x| !x.eq_ignore_ascii_case(&r.sheet)).unwrap_or(false) {
                return None;
            }
            sheet = Some(r.sheet.clone());
            bb = Some(match bb {
                None => r.range,
                Some(b) => Range::new(b.r1.min(r.range.r1), b.c1.min(r.range.c1), b.r2.max(r.range.r2), b.c2.max(r.range.c2)),
            });
        }
    }
    Some(DataRef { sheet: sheet?, range: bb? })
}

/// Read a custom document property (docProps/custom.xml) as text.
pub fn read_custom_property(path: &Path, name: &str) -> Option<String> {
    let f = std::fs::File::open(path).ok()?;
    let mut z = zip::ZipArchive::new(f).ok()?;
    let xml = read_part(&mut z, "docProps/custom.xml")?;
    let re = regex::Regex::new(r#"(?s)<property\s[^>]*name="([^"]*)"[^>]*>(.*?)</property>"#).unwrap();
    for c in re.captures_iter(&xml) {
        if unxml(&c[1]) == name {
            let inner = &c[2];
            let v = regex::Regex::new(r"(?s)<vt:lpwstr>(.*?)</vt:lpwstr>").unwrap().captures(inner).map(|m| unxml(&m[1]));
            return v;
        }
    }
    None
}

// ---------------------------------------------------------------------------
// Keeping charts from Excel as they were
// ---------------------------------------------------------------------------

use crate::chart::{OrigPart, OrigRel};

fn orig_rels(z: &mut zip::ZipArchive<std::fs::File>, part: &str) -> Vec<OrigRel> {
    let (dir, file) = part.rsplit_once('/').unwrap_or(("", part));
    let rels_name = if dir.is_empty() { format!("_rels/{}.rels", file) } else { format!("{}/_rels/{}.rels", dir, file) };
    let Some(xml) = read_part(z, &rels_name) else { return vec![] };
    let re = regex::Regex::new(r"<(?:\w+:)?Relationship\s[^>]*>").unwrap();
    re.find_iter(&xml)
        .filter_map(|m| {
            let t = m.as_str();
            let id = attr(t, "Id")?;
            let target = attr(t, "Target")?;
            let external = attr(t, "TargetMode").map(|m| m == "External").unwrap_or(false);
            Some(OrigRel { id, ty: attr(t, "Type").unwrap_or_default(), target: if external { target } else { resolve_target(part, &target) }, external })
        })
        .collect()
}

fn content_type_of(ctypes: &str, part: &str) -> String {
    let ov = regex::Regex::new(&format!(r#"<Override\s[^>]*PartName="/{}"[^>]*>"#, regex::escape(part))).unwrap();
    if let Some(m) = ov.find(ctypes) {
        if let Some(t) = attr(m.as_str(), "ContentType") {
            return t;
        }
    }
    let ext = part.rsplit('.').next().unwrap_or("").to_lowercase();
    let de = regex::Regex::new(r#"<Default\s[^>]*>"#).unwrap();
    for m in de.find_iter(ctypes) {
        if attr(m.as_str(), "Extension").map(|e| e.to_lowercase() == ext).unwrap_or(false) {
            if let Some(t) = attr(m.as_str(), "ContentType") {
                return t;
            }
        }
    }
    "application/octet-stream".into()
}

/// Copy a part and everything it links to.
fn capture_part(z: &mut zip::ZipArchive<std::fs::File>, name: &str, external: bool, ctypes: &str, seen: &mut std::collections::HashSet<String>, out: &mut Vec<OrigPart>) {
    if external || !seen.insert(name.to_string()) {
        return;
    }
    let data = {
        let Ok(mut e) = z.by_name(name) else { return };
        let mut v = Vec::new();
        if e.read_to_end(&mut v).is_err() {
            return;
        }
        v
    };
    let rels = orig_rels(z, name);
    out.push(OrigPart { name: name.to_string(), data, content_type: content_type_of(ctypes, name), rels: rels.clone() });
    for r in &rels {
        capture_part(z, &r.target, r.external, ctypes, seen, out);
    }
}

fn esc_xml(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

/// The cells of a chart reference such as `Sheet1!$A$1:$A$5` or `('My data'!$A$1,'My data'!$A$3)`.
fn ref_cells(wb: &Workbook, f: &str) -> Option<Vec<(usize, u32, u32)>> {
    let f = f.trim().trim_start_matches('(').trim_end_matches(')');
    let mut out = Vec::new();
    for part in f.split(',') {
        let (sheet, addr) = part.trim().rsplit_once('!')?;
        let sheet = sheet.trim_matches('\'').replace("''", "'");
        let si = wb.sheet_index(&sheet)?;
        let rg = crate::address::parse_range(&addr.replace('$', ""))?;
        if rg.rows() as u64 * rg.cols() as u64 > 1_000_000 {
            return None;
        }
        for r in rg.r1..=rg.r2 {
            for c in rg.c1..=rg.c2 {
                out.push((si, r, c));
            }
        }
    }
    Some(out)
}

fn num_text(n: f64) -> String {
    if n.fract() == 0.0 && n.abs() < 1e15 { format!("{}", n as i64) } else { format!("{}", n) }
}

/// Bring every cached value in chart XML up to date with the workbook, adding caches where
/// they're missing. Excel shows these caches when it opens a file, so without them series
/// names and values can show up blank.
pub fn refresh_caches(xml: &str, wb: &Workbook) -> String {
    let re = regex::Regex::new(r"(?s)<c:(numRef|strRef)>(.*?)</c:(?:numRef|strRef)>").unwrap();
    re.replace_all(xml, |c: &regex::Captures| {
        let kind = &c[1];
        let inner = &c[2];
        let Some(f) = between(inner, "<c:f>", "</c:f>").map(unxml) else { return c[0].to_string() };
        let Some(cells) = ref_cells(wb, &f) else { return c[0].to_string() };
        let mut body = String::new();
        if kind == "numRef" {
            let code = between(inner, "<c:formatCode>", "</c:formatCode>").map(|s| s.to_string()).unwrap_or_else(|| {
                cells.iter().find_map(|(s, r, cc)| wb.sheets[*s].get(*r, *cc).map(|_| wb.style(wb.sheets[*s].style_id(*r, *cc)).num_fmt.clone())).filter(|f| !f.is_empty()).map(|f| esc_xml(&f)).unwrap_or_else(|| "General".into())
            });
            body.push_str(&format!("<c:numCache><c:formatCode>{}</c:formatCode><c:ptCount val=\"{}\"/>", code, cells.len()));
            for (i, (s, r, cc)) in cells.iter().enumerate() {
                // as Excel: text in a numeric series is cached as 0, TRUE/FALSE as 1/0
                let v = match wb.sheets[*s].value_ref(*r, *cc) {
                    Some(crate::value::Value::Number(n)) => Some(*n),
                    Some(crate::value::Value::Text(t)) if !t.is_empty() => Some(0.0),
                    Some(crate::value::Value::Bool(b)) => Some(if *b { 1.0 } else { 0.0 }),
                    _ => None,
                };
                if let Some(n) = v {
                    body.push_str(&format!("<c:pt idx=\"{}\"><c:v>{}</c:v></c:pt>", i, num_text(n)));
                }
            }
            body.push_str("</c:numCache>");
        } else {
            body.push_str(&format!("<c:strCache><c:ptCount val=\"{}\"/>", cells.len()));
            for (i, (s, r, cc)) in cells.iter().enumerate() {
                let t = wb.display(*s, *r, *cc).text;
                if !t.is_empty() {
                    body.push_str(&format!("<c:pt idx=\"{}\"><c:v>{}</c:v></c:pt>", i, esc_xml(&t)));
                }
            }
            body.push_str("</c:strCache>");
        }
        // keep anything after the cache (extension lists)
        let tail = inner.find("</c:numCache>").map(|i| &inner[i + 13..]).or_else(|| inner.find("</c:strCache>").map(|i| &inner[i + 13..])).unwrap_or("");
        format!("<c:{k}><c:f>{}</c:f>{}{}</c:{k}>", esc_xml(&f), body, tail, k = kind)
    })
    .into_owned()
}

/// Line and scatter series need an explicit "not smoothed", or Excel draws them smoothed.
fn add_smooth_off(xml: &str) -> String {
    let mut out = String::with_capacity(xml.len() + 64);
    let mut rest = xml;
    while let Some(i) = rest.find("<c:ser>") {
        let Some(j) = rest[i..].find("</c:ser>") else { break };
        let ser = &rest[i..i + j];
        out.push_str(&rest[..i]);
        // only series inside line and scatter charts
        let before = &xml[..xml.len() - rest.len() + i];
        let in_line = before.rfind("<c:lineChart>").max(before.rfind("<c:scatterChart>")) > before.rfind("</c:lineChart>").max(before.rfind("</c:scatterChart>")).max(before.rfind("<c:barChart>")).max(before.rfind("<c:areaChart>")).max(before.rfind("<c:pieChart>")).max(before.rfind("<c:doughnutChart>"));
        if in_line && !ser.contains("<c:smooth") {
            match ser.find("<c:extLst>") {
                Some(k) => {
                    out.push_str(&ser[..k]);
                    out.push_str("<c:smooth val=\"0\"/>");
                    out.push_str(&ser[k..]);
                }
                None => {
                    out.push_str(ser);
                    out.push_str("<c:smooth val=\"0\"/>");
                }
            }
        } else {
            out.push_str(ser);
        }
        rest = &rest[i + j..];
    }
    out.push_str(rest);
    out
}

/// Point an original chart's series at the chart's current data (it may have moved with
/// inserted rows or a renamed sheet).
fn patch_refs(xml: &str, ch: &Chart) -> String {
    let fmt_ref = |r: &DataRef| format!("{}!{}", crate::chart::quote_sheet(&r.sheet), Range::new(r.range.r1, r.range.c1, r.range.r2, r.range.c2).to_a1_abs());
    let plot_start = xml.find("<c:plotArea").unwrap_or(0);
    let mut out = String::from(&xml[..plot_start]);
    let mut rest = &xml[plot_start..];
    let mut i = 0;
    let scatter = ch.kind == ChartKind::Scatter;
    while let Some(a) = rest.find("<c:ser>") {
        let Some(b) = rest[a..].find("</c:ser>") else { break };
        out.push_str(&rest[..a]);
        let mut ser = rest[a..a + b].to_string();
        if let Some(s) = ch.series.get(i) {
            let set = |ser: &mut String, tag: &str, r: &Option<DataRef>| {
                let Some(r) = r else { return };
                let (open, close) = (format!("<{}>", tag), format!("</{}>", tag));
                if let (Some(x), Some(y)) = (ser.find(&open), ser.find(&close)) {
                    let block = &ser[x..y];
                    if let (Some(f1), Some(f2)) = (block.find("<c:f>"), block.find("</c:f>")) {
                        let nb = format!("{}<c:f>{}</c:f>{}", &block[..f1], esc_xml(&fmt_ref(r)), &block[f2 + 6..]);
                        ser.replace_range(x..y, &nb);
                    }
                }
            };
            set(&mut ser, "c:tx", &s.name_ref);
            set(&mut ser, if scatter { "c:xVal" } else { "c:cat" }, &s.cats);
            set(&mut ser, if scatter { "c:yVal" } else { "c:val" }, &s.vals);
        }
        i += 1;
        out.push_str(&ser);
        rest = &rest[a + b..];
        // only the first chart group belongs to Tabula's model
        if let (Some(n), Some(e)) = (rest.find("<c:ser>"), rest.find("Chart>")) {
            if e < n && i >= ch.series.len() {
                out.push_str(rest);
                return out;
            }
        }
    }
    out.push_str(rest);
    out
}

/// A PivotChart names its PivotTable (`[Book.xlsx]Sheet!PivotTable1`). One that isn't in the
/// file any more leaves an ordinary chart of the same cells.
fn pivot_source(xml: String, pivots: &[(String, String)]) -> String {
    let re = cached_re(r"(?s)<c:pivotSource>.*?<c:name>(.*?)</c:name>.*?</c:pivotSource>").unwrap();
    let Some(c) = re.captures(&xml) else { return xml };
    let full = unxml(&c[1]);
    let at = full.rfind(']').map_or(0, |i| i + 1);
    let (sheet, name) = full[at..].rsplit_once('!').unwrap_or(("", &full[at..]));
    let sheet = sheet.trim_matches('\'');
    if pivots.iter().any(|p| p.0.eq_ignore_ascii_case(sheet) && p.1.eq_ignore_ascii_case(name)) {
        return xml;
    }
    let mut same = pivots.iter().filter(|p| p.1.eq_ignore_ascii_case(name));
    match (same.next(), same.next()) {
        // its sheet has been renamed
        (Some(p), None) => xml.replacen(&format!("<c:name>{}</c:name>", &c[1]), &format!("<c:name>{}</c:name>", esc_xml(&format!("{}{}!{}", &full[..at], p.0, p.1))), 1),
        _ => {
            let bare = re.replace(&xml, "").to_string();
            cached_re(r"(?s)<c:pivotFmts>.*?</c:pivotFmts>").unwrap().replace(&bare, "").to_string()
        }
    }
}

/// After saving: put back charts from Excel that weren't changed in Tabula, and refresh the
/// cached data in every chart.
pub fn post_charts(path: &Path, wb: &Workbook, plan: &ChartPlan, pivots: &[(String, String)]) -> Result<(), String> {
    if plan.written.is_empty() {
        return Ok(());
    }
    let parts = plan.parts(wb.sheets.len());
    let f = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut z = zip::ZipArchive::new(f).map_err(|e| e.to_string())?;
    let mut files: Vec<(String, Vec<u8>)> = Vec::new();
    for i in 0..z.len() {
        let mut e = z.by_index(i).map_err(|e| e.to_string())?;
        let mut v = Vec::new();
        e.read_to_end(&mut v).map_err(|e| e.to_string())?;
        files.push((e.name().to_string(), v));
    }
    let get = |files: &Vec<(String, Vec<u8>)>, n: &str| files.iter().position(|f| f.0 == n);
    let mut overrides: Vec<(String, String)> = Vec::new();
    let mut counter = 0;
    for (part, si, ci) in parts {
        let Some(ch) = wb.sheets.get(si).and_then(|s| s.charts.get(ci)) else { continue };
        let Some(pi) = get(&files, &part) else { continue };
        let xml = match (&ch.origin.0, ch.unchanged_since_import()) {
            (Some(o), true) => {
                // the original chart, its references brought up to date
                let mut map: HashMap<String, String> = HashMap::new();
                for p in &o.parts {
                    counter += 1;
                    let (dir, file) = p.name.rsplit_once('/').unwrap_or(("xl", &p.name));
                    map.insert(p.name.clone(), format!("{}/tabula{}_{}", dir, counter, file));
                }
                let rels_xml = |rels: &[OrigRel]| -> String {
                    let mut x = String::from("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
                    for r in rels {
                        if r.external {
                            x.push_str(&format!("<Relationship Id=\"{}\" Type=\"{}\" Target=\"{}\" TargetMode=\"External\"/>", esc_xml(&r.id), esc_xml(&r.ty), esc_xml(&r.target)));
                        } else if let Some(n) = map.get(&r.target) {
                            x.push_str(&format!("<Relationship Id=\"{}\" Type=\"{}\" Target=\"/{}\"/>", esc_xml(&r.id), esc_xml(&r.ty), esc_xml(n)));
                        }
                    }
                    x.push_str("</Relationships>");
                    x
                };
                for p in &o.parts {
                    let n = map[&p.name].clone();
                    files.push((n.clone(), p.data.clone()));
                    overrides.push((n.clone(), p.content_type.clone()));
                    if !p.rels.is_empty() {
                        let (dir, file) = n.rsplit_once('/').unwrap();
                        files.push((format!("{}/_rels/{}.rels", dir, file), rels_xml(&p.rels).into_bytes()));
                    }
                }
                let (dir, file) = part.rsplit_once('/').unwrap();
                let rn = format!("{}/_rels/{}.rels", dir, file);
                if let Some(ri) = get(&files, &rn) {
                    files.remove(ri);
                }
                if !o.rels.is_empty() {
                    files.push((rn, rels_xml(&o.rels).into_bytes()));
                }
                patch_refs(&o.xml, ch)
            }
            _ => add_smooth_off(&String::from_utf8_lossy(&files[pi].1)),
        };
        files[pi].1 = put_names(refresh_caches(&pivot_source(xml, pivots), wb), ch).into_bytes();
    }
    if !overrides.is_empty() {
        if let Some(ci) = get(&files, "[Content_Types].xml") {
            let mut ct = String::from_utf8_lossy(&files[ci].1).to_string();
            let add: String = overrides.iter().map(|(n, t)| format!("<Override PartName=\"/{}\" ContentType=\"{}\"/>", esc_xml(n), esc_xml(t))).collect();
            ct = ct.replacen("</Types>", &format!("{}</Types>", add), 1);
            files[ci].1 = ct.into_bytes();
        }
    }
    let tmp = path.with_extension("tabula-tmp");
    {
        let out = std::fs::File::create(&tmp).map_err(|e| e.to_string())?;
        let mut zw = zip::ZipWriter::new(out);
        let opts = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        for (n, d) in &files {
            zw.start_file(n.as_str(), opts).map_err(|e| e.to_string())?;
            std::io::Write::write_all(&mut zw, d).map_err(|e| e.to_string())?;
        }
        zw.finish().map_err(|e| e.to_string())?;
    }
    std::fs::rename(&tmp, path).map_err(|e| e.to_string())
}

#[cfg(test)]
mod tests {
    #[test]
    fn pivot_charts_keep_a_table_that_is_there() {
        let x = "<c:chartSpace><c:pivotSource><c:name>[Book 1.xlsx]Old &amp; new!PivotTable1</c:name><c:fmtId val=\"0\"/></c:pivotSource><c:chart><c:pivotFmts><c:pivotFmt/></c:pivotFmts></c:chart></c:chartSpace>".to_string();
        let on = |s: &str, n: &str| vec![(s.to_string(), n.to_string())];
        assert_eq!(super::pivot_source(x.clone(), &on("Old & new", "PivotTable1")), x);
        assert!(super::pivot_source(x.clone(), &on("Newer", "PivotTable1")).contains("<c:name>[Book 1.xlsx]Newer!PivotTable1</c:name>"));
        assert_eq!(super::pivot_source(x, &on("Newer", "Other")), "<c:chartSpace><c:chart></c:chart></c:chartSpace>");
    }
}
