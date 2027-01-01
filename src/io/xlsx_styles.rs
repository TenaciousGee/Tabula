//! Styles of an .xlsx file, read the way Excel applies them: fonts, fills, borders, number
//! formats, alignment, theme and indexed colours, and the formats of conditional formatting.
//!
//! A cell format's own font, fill, border and number format always count, whatever its "apply"
//! flags (and those of the named style it is based on, such as Comma or Currency) say. Excel
//! only uses the flags when a named style is edited; obeying them loses formatting.

use crate::workbook::*;
use quick_xml::events::Event;

/// A small XML tree, for the parts of a file that aren't cell data.
#[derive(Default, Debug, Clone)]
pub struct Node {
    pub name: String,
    attrs: Vec<(String, String)>,
    pub kids: Vec<Node>,
    pub text: String,
}

impl Node {
    pub fn get(&self, a: &str) -> Option<&str> {
        self.attrs.iter().find(|(k, _)| k == a).map(|(_, v)| v.as_str())
    }
    pub fn attrs(&self) -> impl Iterator<Item = (&str, &str)> {
        self.attrs.iter().map(|(k, v)| (k.as_str(), v.as_str()))
    }
    pub fn num<T: std::str::FromStr>(&self, a: &str) -> Option<T> {
        self.get(a).and_then(|v| v.trim().parse().ok())
    }
    /// An on/off attribute (`d` when absent).
    pub fn on(&self, a: &str, d: bool) -> bool {
        self.get(a).map(|v| matches!(v, "1" | "true" | "on")).unwrap_or(d)
    }
    pub fn kid(&self, n: &str) -> Option<&Node> {
        self.kids.iter().find(|k| k.name == n)
    }
    pub fn all<'a>(&'a self, n: &'a str) -> impl Iterator<Item = &'a Node> {
        self.kids.iter().filter(move |k| k.name == n)
    }
    /// Every element called `n`, at any depth.
    pub fn find_all<'a>(&'a self, n: &str, out: &mut Vec<&'a Node>) {
        for k in &self.kids {
            if k.name == n {
                out.push(k);
            }
            k.find_all(n, out);
        }
    }
    /// The element as XML again.
    pub fn to_xml(&self) -> String {
        let esc = |s: &str| s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;");
        let mut o = format!("<{}", self.name);
        for (k, v) in &self.attrs {
            o.push_str(&format!(" {}=\"{}\"", k, esc(v)));
        }
        if self.kids.is_empty() && self.text.is_empty() {
            return o + "/>";
        }
        format!("{}>{}{}</{}>", o, esc(&self.text), self.kids.iter().map(|k| k.to_xml()).collect::<String>(), self.name)
    }
    /// A flag element such as <b/> or <b val="0"/>.
    fn flag(&self, n: &str) -> bool {
        self.kid(n).map(|k| k.on("val", true)).unwrap_or(false)
    }
}

/// Parses XML into a tree (namespace prefixes dropped). Stray end tags are ignored.
pub fn parse_xml(xml: &[u8]) -> Option<Node> {
    let mut r = quick_xml::Reader::from_reader(xml);
    r.config_mut().trim_text(false);
    r.config_mut().check_end_names = false;
    r.config_mut().allow_unmatched_ends = true;
    let mut stack = vec![Node::default()];
    loop {
        match r.read_event().ok()? {
            ev @ (Event::Start(_) | Event::Empty(_)) => {
                let empty = matches!(ev, Event::Empty(_));
                let (Event::Start(e) | Event::Empty(e)) = ev else { unreachable!() };
                let n = Node {
                    name: String::from_utf8_lossy(e.local_name().as_ref()).into_owned(),
                    attrs: e
                        .attributes()
                        .with_checks(false)
                        .flatten()
                        .map(|a| (String::from_utf8_lossy(a.key.local_name().as_ref()).into_owned(), a.unescape_value().map(|v| v.into_owned()).unwrap_or_default()))
                        .collect(),
                    ..Default::default()
                };
                if empty { stack.last_mut()?.kids.push(n) } else { stack.push(n) }
            }
            Event::End(e) => {
                let name = e.local_name();
                if stack.len() > 1 && stack.last()?.name.as_bytes() == name.as_ref() {
                    let n = stack.pop()?;
                    stack.last_mut()?.kids.push(n);
                }
            }
            Event::Text(t) => stack.last_mut()?.text.push_str(&t.unescape().unwrap_or_default()),
            Event::CData(t) => stack.last_mut()?.text.push_str(&String::from_utf8_lossy(&t)),
            Event::Eof => break,
            _ => {}
        }
    }
    while stack.len() > 1 {
        let n = stack.pop()?;
        stack.last_mut()?.kids.push(n);
    }
    stack.pop()
}

/// The colours a file's cells can refer to: its theme and the numbered palette.
#[derive(Clone, Debug)]
pub struct Palette {
    pub(super) theme: Vec<u32>,
    pub(super) indexed: Vec<u32>,
}

const INDEXED: [u32; 64] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF,
    0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333,
];

/// A theme with other colours, for files that keep only those.
pub fn theme_of(colours: Vec<u32>) -> std::sync::Arc<Theme> {
    let base = office_theme();
    if base.colours == colours {
        return base;
    }
    let mut xml = String::from_utf8_lossy(&base.xml).to_string();
    // (colours have the background before the text, the file the other way round)
    for (tag, i) in [("dk1", 1), ("lt1", 0), ("dk2", 3), ("lt2", 2), ("accent1", 4), ("accent2", 5), ("accent3", 6), ("accent4", 7), ("accent5", 8), ("accent6", 9), ("hlink", 10), ("folHlink", 11)] {
        let (open, close) = (format!("<a:{}>", tag), format!("</a:{}>", tag));
        if let (Some(a), Some(b)) = (xml.find(&open), xml.find(&close)) {
            xml.replace_range(a + open.len()..b, &format!("<a:srgbClr val=\"{:06X}\"/>", colours[i]));
        }
    }
    std::sync::Arc::new(Theme { xml: xml.into_bytes(), colours })
}

/// The theme of a new workbook in Excel since 2023, as Excel writes it.
pub fn office_theme() -> std::sync::Arc<Theme> {
    static T: std::sync::OnceLock<std::sync::Arc<Theme>> = std::sync::OnceLock::new();
    T.get_or_init(|| {
        let xml = include_bytes!("office_theme.xml").to_vec();
        std::sync::Arc::new(Theme { colours: Palette::new(Some(&xml), None).theme, xml })
    })
    .clone()
}

/// The theme from before 2013, which Excel gives files without one: lt1, dk1, lt2, dk2, accents, links.
pub const THEME: [u32; 12] = [0xFFFFFF, 0x000000, 0xEEECE1, 0x1F497D, 0x4F81BD, 0xC0504D, 0x9BBB59, 0x8064A2, 0x4BACC6, 0xF79646, 0x0000FF, 0x800080];

fn rgb(s: &str) -> Option<u32> {
    let s = s.trim().trim_start_matches('#');
    let s = if s.len() == 8 { &s[2..] } else { s };
    u32::from_str_radix(s, 16).ok().filter(|_| s.len() == 6)
}

/// Lightens (tint above 0) or darkens a colour as Excel does: in whole steps of a 240-level
/// hue, lightness and saturation scale, which is why its shades differ slightly from a blend.
pub fn apply_tint(c: u32, tint: f64) -> u32 {
    if tint == 0.0 {
        return c;
    }
    // files hold tints a hair off (0.79998 for 80%); Excel works with the round figure
    let whole = (tint * 100.0).round() / 100.0;
    let tint = if (whole - tint).abs() < 1e-4 { whole } else { tint };
    // the few shades of its current palette that the sums below miss by one level
    const EXACT: [(u32, f64, u32); 5] = [(0x156082, -0.5, 0x0A3041), (0x196B24, -0.5, 0x0C3512), (0x0F9ED5, -0.25, 0x0B769F), (0xA02B93, -0.25, 0x78206E), (0xA02B93, -0.5, 0x501549)];
    if let Some(e) = EXACT.iter().find(|e| e.0 == c && e.1 == tint) {
        return e.2;
    }
    // greys have no hue to work out, and Excel rounds them to the nearest level
    if c >> 16 & 255 == c >> 8 & 255 && c >> 8 & 255 == c & 255 {
        let v = (c & 255) as f64;
        let v = (if tint < 0.0 { v * (1.0 + tint) } else { v * (1.0 - tint) + 255.0 * tint }).round().clamp(0.0, 255.0) as u32;
        return (v << 16) | (v << 8) | v;
    }
    const H: i32 = 240;
    const M: i32 = 255;
    let (r, g, b) = (((c >> 16) & 255) as i32, ((c >> 8) & 255) as i32, (c & 255) as i32);
    let (mx, mn) = (r.max(g).max(b), r.min(g).min(b));
    let l = ((mx + mn) * H + M) / (2 * M);
    let (mut h, mut s) = (160, 0);
    if mx != mn {
        let d = mx - mn;
        s = if l <= H / 2 { (d * H + (mx + mn) / 2) / (mx + mn) } else { (d * H + (2 * M - mx - mn) / 2) / (2 * M - mx - mn) };
        let f = |x: i32| ((mx - x) * (H / 6) + d / 2) / d;
        let (rd, gd, bd) = (f(r), f(g), f(b));
        h = if r == mx { bd - gd } else if g == mx { H / 3 + rd - bd } else { 2 * H / 3 + gd - rd };
        h = h.rem_euclid(H);
    }
    let lf = l as f64;
    let l = if tint < 0.0 { lf * (1.0 + tint) } else { lf * (1.0 - tint) + (H as f64) * tint };
    let l = (l + 1e-9).floor().clamp(0.0, H as f64) as i32;
    if s == 0 {
        let v = (l * M / H).clamp(0, 255) as u32;
        return (v << 16) | (v << 8) | v;
    }
    let m2 = if l <= H / 2 { (l * (H + s) + H / 2) / H } else { l + s - (l * s + H / 2) / H };
    let m1 = 2 * l - m2;
    let hue = |h: i32| -> i32 {
        let h = h.rem_euclid(H);
        if h < H / 6 {
            m1 + ((m2 - m1) * h + H / 12) / (H / 6)
        } else if h < H / 2 {
            m2
        } else if h < H * 2 / 3 {
            m1 + ((m2 - m1) * (H * 2 / 3 - h) + H / 12) / (H / 6)
        } else {
            m1
        }
    };
    let ch = |h: i32| ((hue(h) * M + H / 2) / H).clamp(0, 255) as u32;
    (ch(h + H / 3) << 16) | (ch(h) << 8) | ch(h - H / 3)
}

impl Palette {
    pub(super) fn new(theme: Option<&[u8]>, styles: Option<&Node>) -> Palette {
        let mut p = Palette { theme: THEME.to_vec(), indexed: INDEXED.to_vec() };
        if let Some(t) = theme.and_then(parse_xml) {
            let mut v = vec![];
            t.find_all("clrScheme", &mut v);
            if let Some(cs) = v.first() {
                for (i, n) in ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"].iter().enumerate() {
                    let c = cs.kid(n).and_then(|k| k.kids.iter().find_map(|x| if x.name == "sysClr" { x.get("lastClr").and_then(rgb) } else { x.get("val").and_then(rgb) }));
                    if let Some(c) = c {
                        p.theme[i] = c;
                    }
                }
            }
        }
        if let Some(ic) = styles.and_then(|s| s.kid("colors")).and_then(|c| c.kid("indexedColors")) {
            for (i, c) in ic.all("rgbColor").enumerate().take(64) {
                if let Some(v) = c.get("rgb").and_then(rgb) {
                    p.indexed[i] = v;
                }
            }
        }
        p
    }

    /// The colour an element such as <color theme="4" tint="0.4"/> names; None for automatic.
    pub fn color(&self, n: &Node) -> Option<u32> {
        if n.on("auto", false) {
            return None;
        }
        let base = if let Some(v) = n.get("rgb").and_then(rgb) {
            v
        } else if let Some(t) = n.num::<usize>("theme") {
            *self.theme.get(t)?
        } else {
            *self.indexed.get(n.num::<usize>("indexed")?)?
        };
        Some(apply_tint(base, n.num::<f64>("tint").unwrap_or(0.0)))
    }

    fn of(&self, n: Option<&Node>) -> Option<u32> {
        n.and_then(|n| self.color(n))
    }
}

pub(super) fn mix(fg: u32, bg: u32, t: f64) -> u32 {
    let m = |s: u32| ((((fg >> s) & 255) as f64 * t + ((bg >> s) & 255) as f64 * (1.0 - t)).round() as u32) << s;
    m(16) | m(8) | m(0)
}

/// A cell fill as one colour. Dotted and striped patterns become their average shade, and
/// gradients the shade half way.
fn fill(n: &Node, p: &Palette, dxf: bool) -> Option<u32> {
    if let Some(g) = n.kid("gradientFill") {
        let c: Vec<u32> = g.all("stop").filter_map(|s| p.of(s.kid("color"))).collect();
        return Some(mix(*c.first()?, *c.last()?, 0.5));
    }
    let pf = n.kid("patternFill")?;
    let (fg, bg) = (p.of(pf.kid("fgColor")), p.of(pf.kid("bgColor")));
    let kind = pf.get("patternType");
    if dxf && matches!(kind, None | Some("solid")) {
        // conditional formats keep a solid fill's colour as the background
        return bg.or(fg);
    }
    let share = match kind.unwrap_or("none") {
        "none" => return None,
        "solid" => return Some(fg.unwrap_or(0)),
        "darkGray" => 0.75,
        "mediumGray" | "darkHorizontal" | "darkVertical" | "darkDown" | "darkUp" | "darkGrid" => 0.5,
        "darkTrellis" => 0.75,
        "gray125" => 0.125,
        "gray0625" => 0.0625,
        "lightTrellis" | "lightGrid" => 0.4375,
        _ => 0.25,
    };
    Some(mix(fg.unwrap_or(0), bg.unwrap_or(0xFFFFFF), share))
}

fn border_side(n: Option<&Node>, p: &Palette) -> Border {
    use BorderStyle as B;
    let Some(n) = n else { return Border::default() };
    let style = match n.get("style").unwrap_or("none") {
        "thin" => B::Thin,
        "medium" => B::Medium,
        "thick" => B::Thick,
        "dashed" => B::Dashed,
        "dotted" => B::Dotted,
        "double" => B::Double,
        "hair" => B::Hair,
        "mediumDashed" => B::MediumDashed,
        "dashDot" => B::DashDot,
        "mediumDashDot" => B::MediumDashDot,
        "dashDotDot" => B::DashDotDot,
        "mediumDashDotDot" => B::MediumDashDotDot,
        "slantDashDot" => B::SlantDashDot,
        _ => return Border::default(),
    };
    Border { style, color: p.of(n.kid("color")).unwrap_or(0) }
}

/// left, right, top, bottom
fn borders(n: &Node, p: &Palette) -> [Border; 4] {
    [border_side(n.kid("left").or_else(|| n.kid("start")), p), border_side(n.kid("right").or_else(|| n.kid("end")), p), border_side(n.kid("top"), p), border_side(n.kid("bottom"), p)]
}

/// Excel's built-in number formats. Dates and money follow the computer's region, as in Excel.
pub(super) fn builtin(id: u32) -> Option<String> {
    let cur = super::xlsx::currency();
    // most regions show negatives with a minus sign; the US uses brackets
    let us = cur == "$";
    let neg = |f: String, red: bool| -> String {
        let r = if red { "[Red]" } else { "" };
        if us { format!("{}_);{}({})", f, r, f) } else { format!("{};{}-{}", f, r, f) }
    };
    let money = |d: &str| format!("\"{}\"#,##0{}", cur, d);
    let acc = |c: &str, d: &str, z: &str| {
        let c = if c.is_empty() { String::new() } else { format!("\"{}\"", c) };
        if us { format!("_({c}* #,##0{d}_);_({c}* \\(#,##0{d}\\);_({c}* \"-\"{z}_);_(@_)") } else { format!("_-{c}* #,##0{d}_-;-{c}* #,##0{d}_-;_-{c}* \"-\"{z}_-;_-@_-") }
    };
    Some(match id {
        1 => "0".into(),
        2 => "0.00".into(),
        3 => "#,##0".into(),
        4 => "#,##0.00".into(),
        5 => neg(money(""), false),
        6 => neg(money(""), true),
        7 => neg(money(".00"), false),
        8 => neg(money(".00"), true),
        9 => "0%".into(),
        10 => "0.00%".into(),
        11 => "0.00E+00".into(),
        12 => "# ?/?".into(),
        13 => "# ??/??".into(),
        14 => super::xlsx::short_date().into(),
        15 => "d-mmm-yy".into(),
        16 => "d-mmm".into(),
        17 => "mmm-yy".into(),
        18 => "h:mm AM/PM".into(),
        19 => "h:mm:ss AM/PM".into(),
        20 => "hh:mm".into(),
        21 => "hh:mm:ss".into(),
        22 => format!("{} hh:mm", super::xlsx::short_date()),
        37 => neg("#,##0".into(), false),
        38 => neg("#,##0".into(), true),
        39 => neg("#,##0.00".into(), false),
        40 => neg("#,##0.00".into(), true),
        41 => acc("", "", ""),
        42 => acc(cur, "", ""),
        43 => acc("", ".00", "??"),
        44 => acc(cur, ".00", "??"),
        45 => "mm:ss".into(),
        46 => "[h]:mm:ss".into(),
        47 => "mm:ss.0".into(),
        48 => "##0.0E+0".into(),
        49 => "@".into(),
        _ => return None,
    })
}

fn set_font(st: &mut Style, f: &Node, p: &Palette) {
    if let Some(n) = f.kid("name").and_then(|n| n.get("val")).filter(|n| !n.is_empty()) {
        st.font_name = n.to_string();
    }
    if let Some(s) = f.kid("sz").and_then(|n| n.num::<f64>("val")).filter(|s| *s > 0.0) {
        st.font_size = (s * 10.0).round() as u16;
    }
    st.bold = f.flag("b");
    st.italic = f.flag("i");
    st.strike = f.flag("strike");
    st.underline = underline(f);
    st.script = match f.kid("vertAlign").and_then(|n| n.get("val")) {
        Some("superscript") => 1,
        Some("subscript") => 2,
        _ => 0,
    };
    st.font_color = p.of(f.kid("color")).filter(|c| *c != 0);
}

fn underline(f: &Node) -> Underline {
    match f.kid("u").map(|u| u.get("val").unwrap_or("single")) {
        None | Some("none") => Underline::None,
        Some("double") => Underline::Double,
        Some("singleAccounting") => Underline::SingleAccounting,
        Some("doubleAccounting") => Underline::DoubleAccounting,
        _ => Underline::Single,
    }
}

fn set_alignment(st: &mut Style, a: &Node) {
    st.h_align = match a.get("horizontal").unwrap_or("general") {
        "left" => HAlign::Left,
        "center" => HAlign::Center,
        "right" => HAlign::Right,
        "fill" => HAlign::Fill,
        "justify" | "distributed" => HAlign::Justify,
        "centerContinuous" => HAlign::CenterAcross,
        _ => HAlign::General,
    };
    st.v_align = match a.get("vertical").unwrap_or("bottom") {
        "top" => VAlign::Top,
        "center" | "justify" | "distributed" => VAlign::Center,
        _ => VAlign::Bottom,
    };
    st.wrap = a.on("wrapText", false);
    st.shrink = a.on("shrinkToFit", false);
    st.indent = a.num::<u8>("indent").unwrap_or(0);
    // 0 to 90 turns the text up, 91 to 180 down (as 90 minus the angle), 255 is stacked
    st.rotation = match a.num::<i16>("textRotation").unwrap_or(0) {
        255 => 270,
        r @ 91..=180 => 90 - r,
        r => r,
    };
}

/// A workbook's styles, ready to use.
pub struct Styles {
    /// By cell format number (a cell's s="...").
    pub cells: Vec<Style>,
    /// Formats of conditional formatting (dxfId="...").
    pub dxfs: Vec<CfFormat>,
    pub palette: Palette,
    pub theme: Option<std::sync::Arc<Theme>>,
    /// The styles of its Cell Styles gallery, Normal apart.
    pub named: Vec<crate::cell_styles::CellStyle>,
    pub recent: Vec<u32>,
}

pub fn read(styles: &[u8], theme: Option<&[u8]>) -> Option<Styles> {
    let doc = parse_xml(styles)?;
    let root = doc.kid("styleSheet")?;
    let palette = Palette::new(theme, Some(root));
    let list = |n: &str, item: &'static str| -> Vec<&Node> { root.kid(n).map(|k| k.all(item).collect()).unwrap_or_default() };
    let formats: std::collections::HashMap<u32, String> = list("numFmts", "numFmt").iter().filter_map(|n| Some((n.num("numFmtId")?, n.get("formatCode")?.to_string()))).collect();
    let fonts = list("fonts", "font");
    let fills: Vec<Option<u32>> = list("fills", "fill").iter().map(|n| fill(n, &palette, false)).collect();
    let bords: Vec<[Border; 4]> = list("borders", "border").iter().map(|n| borders(n, &palette)).collect();
    let cell = |xf: &Node| -> Style {
        let mut st = Style::default();
        let at = |a: &str| xf.num::<usize>(a).unwrap_or(0);
        let id = at("numFmtId") as u32;
        if let Some(f) = (id != 14 && id != 22).then(|| formats.get(&id).cloned()).flatten().or_else(|| builtin(id)) {
            st.fixed_date = id != 14 && f == super::xlsx::short_date();
            st.num_fmt = f;
        }
        if let Some(f) = fonts.get(at("fontId")) {
            set_font(&mut st, f, &palette);
        }
        st.fill = fills.get(at("fillId")).copied().flatten();
        if let Some(b) = bords.get(at("borderId")) {
            [st.left, st.right, st.top, st.bottom] = *b;
        }
        if let Some(a) = xf.kid("alignment") {
            set_alignment(&mut st, a);
        }
        if let Some(p) = xf.kid("protection") {
            st.locked = p.on("locked", true);
            st.hidden = p.on("hidden", false);
        }
        st
    };
    // named styles: an entry in cellStyleXfs, and its name in cellStyles
    let base = list("cellStyleXfs", "xf");
    let mut names: std::collections::HashMap<usize, (std::sync::Arc<str>, Option<u8>)> = Default::default();
    for n in list("cellStyles", "cellStyle") {
        // (1 and 2 are outline levels, one name each)
        let id = n.num::<u8>("builtinId").filter(|i| !matches!(i, 1 | 2));
        if let (Some(x), Some(name)) = (n.num::<usize>("xfId"), n.get("name").filter(|_| id != Some(0))) {
            names.insert(x, (name.into(), id));
        }
    }
    let mut used = std::collections::HashSet::new();
    let cells: Vec<Style> = list("cellXfs", "xf")
        .iter()
        .map(|xf| {
            let mut st = cell(xf);
            if let Some((x, (n, _))) = xf.num::<usize>("xfId").and_then(|x| Some((x, names.get(&x)?))) {
                st.cell_style = Some(n.clone());
                used.insert(x);
            }
            st
        })
        .collect();
    let mut named: Vec<(usize, crate::cell_styles::CellStyle)> = names
        .iter()
        // some files have thousands nobody uses
        .filter(|(x, _)| names.len() <= 500 || used.contains(x))
        .filter_map(|(x, (name, builtin))| {
            let xf = base.get(*x)?;
            let on = |a: &str| xf.on(a, true);
            let includes = crate::cell_styles::Includes { number: on("applyNumberFormat"), alignment: on("applyAlignment"), font: on("applyFont"), border: on("applyBorder"), fill: on("applyFill"), protection: on("applyProtection") };
            Some((*x, crate::cell_styles::CellStyle { name: name.clone(), builtin: *builtin, includes, style: Style { cell_style: Some(name.clone()), ..cell(xf) } }))
        })
        .collect();
    named.sort_by_key(|n| n.0);
    let recent = root.kid("colors").and_then(|c| c.kid("mruColors")).map(|m| m.all("color").filter_map(|c| palette.color(c)).take(10).collect()).unwrap_or_default();
    let dxfs = list("dxfs", "dxf").iter().map(|d| dxf(d, &palette)).collect();
    Some(Styles { cells, dxfs, palette, theme: None, named: named.into_iter().map(|n| n.1).collect(), recent })
}

/// The styles of an open .xlsx file.
pub fn read_zip(z: &mut zip::ZipArchive<std::fs::File>) -> Option<Styles> {
    let rels = super::xlsx_charts::rels_of(z, "xl/workbook.xml");
    let mut part = |end: &str| {
        let p = rels.values().find(|(_, ty)| ty.ends_with(end)).map(|(p, _)| p.clone())?;
        let mut e = z.by_name(&p).ok()?;
        let mut v = Vec::new();
        std::io::Read::read_to_end(&mut e, &mut v).ok()?;
        Some(v)
    };
    let theme = part("/theme");
    let mut st = read(&part("/styles")?, theme.as_deref())?;
    if let Some(xml) = theme {
        st.theme = Some(std::sync::Arc::new(Theme { colours: Palette::new(Some(&xml), None).theme, xml }));
    }
    Some(st)
}

/// Table styles made by a workbook's users (<tableStyles>), with their own formats.
pub fn read_table_styles(styles: &[u8], theme: Option<&[u8]>) -> Vec<crate::tables::TableStyle> {
    use crate::tables::{Part, TableStyle};
    let Some(doc) = parse_xml(styles) else { return vec![] };
    let Some(root) = doc.kid("styleSheet") else { return vec![] };
    let p = Palette::new(theme, Some(root));
    let dxfs: Vec<&Node> = root.kid("dxfs").map(|d| d.all("dxf").collect()).unwrap_or_default();
    let part = |e: &Node| -> Option<Part> {
        let d = dxfs.get(e.num::<usize>("dxfId")?)?;
        let f = dxf(d, &p);
        let mut b = [Border::default(); 6];
        b[..4].copy_from_slice(&f.borders);
        if let Some(n) = d.kid("border") {
            b[4] = border_side(n.kid("vertical"), &p);
            b[5] = border_side(n.kid("horizontal"), &p);
        }
        Some(Part { fill: f.fill, font_color: f.font_color, bold: f.bold, italic: f.italic, borders: b, size: e.num("size").unwrap_or(1) })
    };
    let mut out = vec![];
    for t in root.kid("tableStyles").map(|t| t.all("tableStyle").collect::<Vec<_>>()).unwrap_or_default() {
        if !t.on("table", true) {
            continue;
        }
        let mut s = TableStyle { name: t.get("name").unwrap_or("").to_string(), ..Default::default() };
        for e in t.all("tableStyleElement") {
            let to = match e.get("type").unwrap_or("") {
                "wholeTable" => &mut s.whole,
                "headerRow" => &mut s.header,
                "totalRow" => &mut s.totals,
                "firstColumn" => &mut s.first_col,
                "lastColumn" => &mut s.last_col,
                "firstRowStripe" => &mut s.rows[0],
                "secondRowStripe" => &mut s.rows[1],
                "firstColumnStripe" => &mut s.cols[0],
                "secondColumnStripe" => &mut s.cols[1],
                _ => continue,
            };
            *to = part(e);
        }
        out.push(s);
    }
    out
}

/// Excel's name for a kind of line.
pub fn border_name(b: BorderStyle) -> &'static str {
    use BorderStyle as B;
    match b {
        B::None => "none",
        B::Thin => "thin",
        B::Medium => "medium",
        B::Thick => "thick",
        B::Dashed => "dashed",
        B::Dotted => "dotted",
        B::Double => "double",
        B::Hair => "hair",
        B::MediumDashed => "mediumDashed",
        B::DashDot => "dashDot",
        B::MediumDashDot => "mediumDashDot",
        B::DashDotDot => "dashDotDot",
        B::MediumDashDotDot => "mediumDashDotDot",
        B::SlantDashDot => "slantDashDot",
    }
}

fn dxf(d: &Node, p: &Palette) -> CfFormat {
    let mut f = CfFormat { fill: d.kid("fill").and_then(|n| fill(n, p, true)), ..Default::default() };
    if let Some(n) = d.kid("font") {
        f.font_color = p.of(n.kid("color"));
        f.bold = n.flag("b");
        f.italic = n.flag("i");
        f.strike = n.flag("strike");
        f.underline = underline(n);
    }
    f.num_fmt = d.kid("numFmt").and_then(|n| n.get("formatCode")).map(|s| s.to_string());
    if let Some(b) = d.kid("border") {
        f.borders = borders(b, p);
    }
    f
}

/// The conditional formatting in a sheet's XML (Excel's 2010 extension included), in order of
/// priority.
pub fn read_cond_formats(xml: &str, styles: &Styles) -> Vec<CondFormat> {
    if !xml.contains("conditionalFormatting") {
        return vec![];
    }
    let Some(doc) = parse_xml(xml.as_bytes()) else { return vec![] };
    let mut blocks = vec![];
    doc.find_all("conditionalFormatting", &mut blocks);
    let mut out: Vec<(i64, CondFormat)> = vec![];
    // Excel 2010's part of a data bar is kept apart from the rule, which has its id
    let main: std::collections::HashSet<String> = blocks.iter().flat_map(|b| b.all("cfRule")).filter_map(own_id).collect();
    let more: std::collections::HashMap<String, &Node> = blocks.iter().flat_map(|b| b.all("cfRule")).filter_map(|r| Some((r.get("id")?.to_uppercase(), r.kid("dataBar")?))).collect();
    for b in &blocks {
        let sqref = b.get("sqref").map(|s| s.to_string()).or_else(|| b.kid("sqref").map(|s| s.text.clone())).unwrap_or_default();
        let ranges: Vec<crate::address::Range> = sqref.split_whitespace().filter_map(crate::address::parse_range).collect();
        let Some(first) = ranges.first().copied() else { continue };
        // formulas are written for the top left cell of the whole area
        let base = ranges.iter().fold((first.r1, first.c1), |a, r| (a.0.min(r.r1), a.1.min(r.c1)));
        for r in b.all("cfRule") {
            if r.get("id").is_some_and(|i| main.contains(&i.to_uppercase())) {
                continue;
            }
            let Some(rule) = cf_rule(r, styles, own_id(r).and_then(|i| more.get(&i).copied())) else { continue };
            let format = r.kid("dxf").map(|d| dxf(d, &styles.palette)).or_else(|| r.num::<usize>("dxfId").and_then(|i| styles.dxfs.get(i).cloned())).unwrap_or_default();
            let group = if ranges.len() > 1 { new_cf_group() } else { 0 };
            for rg in &ranges {
                let (dr, dc) = (rg.r1 as i64 - base.0 as i64, rg.c1 as i64 - base.1 as i64);
                out.push((r.num::<i64>("priority").unwrap_or(i64::MAX), CondFormat { range: *rg, group, rule: shift_rule(&rule, dr, dc), format: format.clone(), stop_if_true: r.on("stopIfTrue", false) }));
            }
        }
    }
    out.sort_by_key(|x| x.0);
    out.into_iter().map(|x| x.1).collect()
}

pub fn shift_rule(r: &CfRule, dr: i64, dc: i64) -> CfRule {
    let mut r = r.clone();
    if dr != 0 || dc != 0 {
        r.map_formulas(&|f| crate::formula::refs::shift_formula(f, dr, dc));
    }
    r
}

/// A comparison value: a number, a quoted text, or a formula (kept with its =).
pub(super) fn operand(f: &str) -> String {
    let f = f.trim();
    if f.parse::<f64>().is_ok() {
        return f.to_string();
    }
    if f.len() >= 2 && f.starts_with('"') && f.ends_with('"') && !f[1..f.len() - 1].replace("\"\"", "").contains('"') {
        return f[1..f.len() - 1].replace("\"\"", "\"");
    }
    format!("={}", f)
}

/// The id a rule has for its part in the extension.
fn own_id(r: &Node) -> Option<String> {
    r.kid("extLst")?.all("ext").find_map(|e| e.kid("id")).map(|i| i.text.trim().to_uppercase())
}

fn cf_rule(r: &Node, styles: &Styles, more: Option<&Node>) -> Option<CfRule> {
    let fs: Vec<String> = r.kids.iter().filter(|k| k.name == "formula" || k.name == "f").map(|k| k.text.trim().trim_start_matches('=').to_string()).collect();
    let formula = || fs.first().map(|f| CfRule::Formula(format!("={}", f)));
    // the text itself, or the cell it's in: SEARCH(D1,A1), LEFT(A1,LEN(D1))=D1
    let text = |f: fn(String) -> CfRule| {
        r.get("text").map(|t| f(t.to_string())).or_else(|| {
            let x = fs.first()?;
            let re = super::xlsx_charts::cached_re(r"(?i)SEARCH\((\$?[A-Z]{1,3}\$?\d+),|LEN\((\$?[A-Z]{1,3}\$?\d+)\)").unwrap();
            let c = re.captures(x)?;
            Some(f(format!("={}", c.get(1).or(c.get(2))?.as_str())))
        })
    };
    let stops = |n: &Node| -> Vec<CfStop> {
        let colors: Vec<u32> = n.all("color").map(|c| styles.palette.color(c).unwrap_or(0)).collect();
        n.all("cfvo")
            .enumerate()
            .map(|(i, v)| CfStop {
                kind: match v.get("type").unwrap_or("num") {
                    "min" => CfKind::Min,
                    "max" => CfKind::Max,
                    "autoMin" | "autoMax" => CfKind::Auto,
                    "percent" => CfKind::Percent,
                    "percentile" => CfKind::Percentile,
                    "formula" => CfKind::Formula,
                    _ => CfKind::Number,
                },
                // (the lowest and highest values need no number, though some files give one)
                value: v.get("val").map(|s| s.to_string()).or_else(|| v.kid("f").map(|f| f.text.clone())).filter(|_| !matches!(v.get("type"), Some("min" | "max" | "autoMin" | "autoMax"))).unwrap_or_default(),
                color: colors.get(i).copied().unwrap_or(0),
                at_least: v.on("gte", true),
            })
            .collect()
    };
    match r.get("type")? {
        "cellIs" => {
            let op = match r.get("operator").unwrap_or("equal") {
                "greaterThan" => ">",
                "lessThan" => "<",
                "greaterThanOrEqual" => ">=",
                "lessThanOrEqual" => "<=",
                "notEqual" => "<>",
                "between" => "between",
                "notBetween" => "not between",
                _ => "=",
            };
            Some(CfRule::CellIs { op: op.into(), v1: operand(fs.first()?), v2: fs.get(1).map(|f| operand(f)).unwrap_or_default() })
        }
        "containsText" => text(CfRule::TextContains).or_else(formula),
        "beginsWith" => text(CfRule::BeginsWith).or_else(formula),
        "endsWith" => text(CfRule::EndsWith).or_else(formula),
        "notContainsText" => text(CfRule::TextNotContains).or_else(formula),
        "timePeriod" => r.get("timePeriod").filter(|p| crate::condfmt::PERIODS.iter().any(|x| x.0 == *p)).map(|p| CfRule::Date(p.into())).or_else(formula),
        "duplicateValues" => Some(CfRule::Duplicate),
        "uniqueValues" => Some(CfRule::Unique),
        "top10" => Some(CfRule::Top { n: r.num("rank").unwrap_or(10), percent: r.on("percent", false), bottom: r.on("bottom", false) }),
        "aboveAverage" => Some(CfRule::Average { above: r.on("aboveAverage", true), equal: r.on("equalAverage", false), std: r.num("stdDev").unwrap_or(0) }),
        "containsBlanks" => Some(CfRule::Blanks),
        "notContainsBlanks" => Some(CfRule::NoBlanks),
        "containsErrors" => Some(CfRule::Errors),
        "notContainsErrors" => Some(CfRule::NoErrors),
        "colorScale" => {
            crate::condfmt::scale_rule(stops(r.kid("colorScale")?))
        }
        "dataBar" => {
            let d = r.kid("dataBar")?;
            let p = |n: &str, d: &Node| d.kid(n).and_then(|c| styles.palette.color(c));
            let color = p("color", d).or_else(|| p("fillColor", d)).or_else(|| p("fillColor", more?))?;
            let mut b = DataBar { border: None, neg_border: None, ..DataBar::new(color) };
            b.show_value = d.on("showValue", true);
            let ends = |d: &Node| match stops(d).as_slice() {
                [a, z] => Some((a.clone(), z.clone())),
                _ => None,
            };
            // (without the newer part the lowest and highest values are the ends, not nought)
            (b.min, b.max) = ends(d)?;
            if let Some(m) = more.or_else(|| d.kid("fillColor").map(|_| d)) {
                if let Some(e) = ends(m) {
                    (b.min, b.max) = e;
                }
                b.gradient = m.on("gradient", true);
                b.border = p("borderColor", m).filter(|_| m.on("border", false));
                b.neg_color = p("negativeFillColor", m).filter(|_| !m.on("negativeBarColorSameAsPositive", false));
                b.neg_border = p("negativeBorderColor", m).filter(|_| b.border.is_some() && !m.on("negativeBarBorderColorSameAsPositive", true));
                b.direction = match m.get("direction") {
                    Some("leftToRight") => 1,
                    Some("rightToLeft") => 2,
                    _ => 0,
                };
                b.axis = match m.get("axisPosition") {
                    Some("middle") => 1,
                    Some("none") => 2,
                    _ => 0,
                };
                b.axis_color = p("axisColor", m).unwrap_or(0);
                b.show_value &= m.on("showValue", true);
            }
            // (a bar's ends have no colours: the one in the file is the bar's)
            (b.min.color, b.max.color) = (0, 0);
            Some(CfRule::DataBar(Box::new(b)))
        }
        "iconSet" => {
            let d = r.kid("iconSet")?;
            let stops = stops(d);
            let icons = d.on("custom", false).then(|| d.all("cfIcon").map(|i| i.get("iconSet").filter(|s| *s != "NoIcons").map(|s| (s.to_string(), i.num::<u8>("iconId").unwrap_or(0)))).collect::<Vec<_>>()).filter(|v| v.len() == stops.len());
            Some(CfRule::IconSet { set: d.get("iconSet").unwrap_or("3TrafficLights1").to_string(), stops, reverse: d.on("reverse", false), show_value: d.on("showValue", true), icons })
        }
        // anything else comes with an equivalent formula
        _ => formula(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Shades from Excel's own colour picker (Office 2007-2010 and 2013+ themes).
    #[test]
    fn tints_match_excel() {
        for (base, tint, want) in [
            (0x4F81BD, 0.7999816888943144, 0xDCE6F1),
            (0x4F81BD, 0.5999938962981048, 0xB8CCE4),
            (0x4F81BD, 0.3999755851924192, 0x95B3D7),
            (0x4F81BD, -0.249977111117893, 0x366092),
            (0x4F81BD, -0.499984740745262, 0x244062),
            (0x4472C4, 0.7999816888943144, 0xD9E1F2),
            (0x4472C4, 0.5999938962981048, 0xB4C6E7),
            (0x4472C4, 0.3999755851924192, 0x8EA9DB),
            (0x4472C4, -0.249977111117893, 0x305496),
            (0x4472C4, -0.499984740745262, 0x203764),
            (0x70AD47, 0.7999816888943144, 0xE2EFDA),
            (0xFFC000, 0.7999816888943144, 0xFFF2CC),
            (0xFFFFFF, -0.0499893185216834, 0xF2F2F2),
            (0xFFFFFF, -0.14999847407452621, 0xD9D9D9),
            (0xFFFFFF, -0.249977111117893, 0xBFBFBF),
            (0x000000, 0.499984740745262, 0x808080),
            (0x000000, 0.34998626667073579, 0x595959),
        ] {
            let got = apply_tint(base, tint);
            let off = [16, 8, 0].iter().map(|s| (((got >> s) & 255) as i32 - ((want >> s) & 255) as i32).abs()).max().unwrap();
            assert!(off == 0, "{:06X} {:+.2}: {:06X}, Excel {:06X}", base, tint, got, want);
        }
    }

    /// The named style's "apply" flags (here Comma's, all off) don't take a cell's format away.
    #[test]
    fn apply_flags_are_ignored() {
        let x = r#"<styleSheet xmlns="x"><numFmts count="1"><numFmt numFmtId="43" formatCode="_-* #,##0.00_-"/></numFmts><fonts><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="10"/><color theme="4"/><name val="Arial"/></font></fonts><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFFCC"/></patternFill></fill></fills><borders><border/><border><top style="mediumDashDot"><color auto="1"/></top></border></borders><cellStyleXfs><xf/><xf numFmtId="43" applyNumberFormat="0" applyFont="0" applyFill="0" applyBorder="0" applyAlignment="0"/></cellStyleXfs><cellXfs><xf/><xf numFmtId="43" fontId="1" fillId="1" borderId="1" xfId="1"><alignment horizontal="center" vertical="top" textRotation="135" indent="2"/></xf></cellXfs></styleSheet>"#;
        let s = read(x.as_bytes(), None).unwrap();
        let c = &s.cells[1];
        assert_eq!((c.num_fmt.as_str(), c.font_name.as_str(), c.font_size, c.bold), ("_-* #,##0.00_-", "Arial", 100, true));
        assert_eq!((c.fill, c.font_color), (Some(0xFFFFCC), Some(0x4F81BD)));
        assert_eq!((c.top.style, c.top.color), (BorderStyle::MediumDashDot, 0));
        assert_eq!((c.h_align, c.v_align, c.rotation, c.indent), (HAlign::Center, VAlign::Top, -45, 2));
    }

    #[test]
    fn conditional_formats() {
        let st = read(br#"<styleSheet><cellXfs><xf/></cellXfs><dxfs><dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>"#, None).unwrap();
        let x = r#"<worksheet><conditionalFormatting sqref="B2:B9 D2:D9"><cfRule type="expression" dxfId="0" priority="2"><formula>B2&gt;$A2</formula></cfRule></conditionalFormatting></sheetData><conditionalFormatting sqref="C1:C5"><cfRule type="cellIs" dxfId="0" priority="1" operator="equal" stopIfTrue="1"><formula>"No"</formula></cfRule></conditionalFormatting><extLst><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" priority="3"><xm:f>Other!A1=1</xm:f><x14:dxf><fill><patternFill><bgColor theme="5"/></patternFill></fill></x14:dxf></x14:cfRule><xm:sqref>E1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></extLst></worksheet>"#;
        let v = read_cond_formats(x, &st);
        assert_eq!(v.len(), 4);
        assert_eq!(v[0].rule, CfRule::CellIs { op: "=".into(), v1: "No".into(), v2: String::new() });
        assert!(v[0].stop_if_true && v[0].format.bold);
        assert_eq!(v[1].rule, CfRule::Formula("=B2>$A2".into()));
        assert_eq!(v[2].rule, CfRule::Formula("=D2>$A2".into()));
        assert_eq!((v[1].format.fill, v[1].format.font_color), (Some(0xFFC7CE), Some(0x9C0006)));
        assert_eq!((v[3].rule.clone(), v[3].format.fill), (CfRule::Formula("=Other!A1=1".into()), Some(0xC0504D)));
    }
}
