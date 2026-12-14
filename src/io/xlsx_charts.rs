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

/// Add a sheet's charts to a rust_xlsxwriter worksheet.
pub fn write_charts(ws: &mut xw::Worksheet, sh: &Sheet, wb: &Workbook) -> Vec<String> {
    let mut warnings = vec![];
    for (ci, ch) in sh.charts.iter().enumerate() {
        let mut c = xw::Chart::new(xw_type(ch));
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
                if ch.kind == ChartKind::Scatter {
                    ln.set_hidden(true);
                }
                ser.set_format(xw::ChartFormat::new().set_line(&ln));
                if ch.kind == ChartKind::Scatter || s.fmt.markers.unwrap_or(ch.markers) {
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
        if let Err(e) = ws.insert_chart_with_offset(ch.row, ch.col as u16, &c, ch.dx.max(0.0) as u32, ch.dy.max(0.0) as u32) {
            warnings.push(format!("Chart {} on '{}' could not be saved: {}", ci + 1, sh.name, e));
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

pub(crate) fn unxml(s: &str) -> String {
    s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", "\"").replace("&apos;", "'").replace("&amp;", "&")
}

pub(crate) fn attr(tag: &str, a: &str) -> Option<String> {
    let re = regex::Regex::new(&format!(r#"(?:^|\s)(?:\w+:)?{}="([^"]*)""#, regex::escape(a))).unwrap();
    re.captures(tag).map(|c| unxml(&c[1]))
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

fn parse_chart(xml: &str) -> Option<Chart> {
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
    ];
    // first chart type in the plot area (combo charts keep the first type)
    let (tag, mut kind, body) = kinds.iter().filter_map(|(t, k)| plot.find(&format!("<{}", t)).map(|p| (p, *t, *k))).min_by_key(|x| x.0).and_then(|(_, t, k)| elements(plot, t).into_iter().next().map(|b| (t, k, b)))?;
    let _ = tag;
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
        let mut fmt = crate::chart::SeriesFmt::default();
        let own = strip(ser, &["c:dPt", "c:marker", "c:dLbls", "c:tx", "c:cat", "c:val", "c:xVal", "c:yVal", "c:trendline", "c:errBars"]);
        if let Some(sp) = elements(&own, "c:spPr").into_iter().next() {
            let (lc, lw, _) = sppr_line(sp);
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
        ch.series.push(Series { name_ref, name_text, cats, vals, fmt });
    }
    // colours that match the automatic ones aren't overrides
    for i in 0..ch.series.len() {
        let auto = crate::chart::series_color(ch.style, i);
        let f = &mut ch.series[i].fmt;
        if ch.kind.is_round() {
            if f.fill == Some(auto) {
                f.fill = None;
            }
            f.points.retain(|(j, c)| *c != crate::chart::series_color(0, *j));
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

fn parse_marker(s: &str) -> Option<(u32, u32, f64, f64)> {
    let num = |t: &str| -> Option<f64> { between(s, &format!("<xdr:{}>", t), &format!("</xdr:{}>", t)).and_then(|v| v.trim().parse().ok()) };
    Some((num("col")? as u32, num("row")? as u32, num("colOff").unwrap_or(0.0) / EMU_PER_PX, num("rowOff").unwrap_or(0.0) / EMU_PER_PX))
}

/// Read every chart in an XLSX file and attach them to the matching sheets. Charts whose
/// size is given by a cell span use the sheet's column widths and row heights.
pub fn read_charts(path: &Path, wb: &mut Workbook) {
    let Ok(f) = std::fs::File::open(path) else { return };
    let Ok(mut z) = zip::ZipArchive::new(f) else { return };
    let Some(wbxml) = read_part(&mut z, "xl/workbook.xml") else { return };
    let wb_rels = rels_of(&mut z, "xl/workbook.xml");
    let re = regex::Regex::new(r"<(?:\w+:)?sheet\s[^>]*>").unwrap();
    let sheets: Vec<(String, String)> = re.find_iter(&wbxml).filter_map(|m| Some((attr(m.as_str(), "name")?, attr(m.as_str(), "id")?))).collect();
    for (name, rid) in sheets {
        let Some((sheet_part, _)) = wb_rels.get(&rid).cloned() else { continue };
        let srels = rels_of(&mut z, &sheet_part);
        for (dpart, ty) in srels.values() {
            if !ty.ends_with("/drawing") {
                continue;
            }
            let Some(dxml) = read_part(&mut z, dpart) else { continue };
            let drels = rels_of(&mut z, dpart);
            let mut anchors = vec![];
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
                let Some(cxml) = read_part(&mut z, &cpart) else { continue };
                let Some(mut ch) = parse_chart(&cxml) else { continue };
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
                    if d.len() == 1 || ch.kind.is_round() {
                        ch.title = d[0].name.clone();
                        ch.auto_title = true;
                    } else {
                        ch.show_title = false;
                    }
                }
                // remember the source block when the series form one rectangle
                ch.source = infer_source(&ch);
                wb.sheets[si].charts.push(ch);
            }
        }
    }
}

/// Reconstruct the block of cells a chart's series came from, if they form one rectangle.
fn infer_source(ch: &Chart) -> Option<DataRef> {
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
