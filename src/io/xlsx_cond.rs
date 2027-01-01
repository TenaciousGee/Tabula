//! Writes conditional formatting as Excel does. rust_xlsxwriter puts a placeholder where each rule
//! goes (which also gives it its format); the rules themselves take their places afterwards.

use crate::address::col_to_letters;
use crate::condfmt::{CfItem, as_formula, base_of, items};
use crate::workbook::*;
use rust_xlsxwriter as xw;
use std::fmt::Write;

const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM: &str = "http://schemas.microsoft.com/office/excel/2006/main";

fn esc(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

fn sqref(i: &CfItem) -> String {
    i.ranges.iter().map(|r| r.to_a1()).collect::<Vec<_>>().join(" ")
}

/// Whether a rule's cells get a format of their own.
fn has_format(r: &CfRule) -> bool {
    !matches!(r, CfRule::ColorScale { .. } | CfRule::ColorScale2 { .. } | CfRule::ColorScale3 { .. } | CfRule::DataBar(_) | CfRule::IconSet { .. })
}

/// Puts the placeholders in.
pub fn mark(ws: &mut xw::Worksheet, sh: &Sheet, si: usize, format: &dyn Fn(&CfFormat) -> xw::Format) -> Vec<String> {
    let mut warnings = vec![];
    for (k, i) in items(&sh.cond_formats).iter().enumerate() {
        let r = i.ranges[0];
        let mut f = xw::ConditionalFormatFormula::new().set_rule(format!("=\"TABULA:{}:{}\"", si, k).as_str()).set_multi_range(sqref(i));
        if has_format(&i.rule) {
            f = f.set_format(format(&i.format));
        }
        if let Err(e) = ws.add_conditional_format(r.r1, r.c1 as u16, r.r2, r.c2 as u16, &f) {
            warnings.push(format!("Conditional format on {} skipped: {}", r.to_a1(), e));
        }
    }
    warnings
}

fn value(v: &str) -> String {
    let f = match v.strip_prefix('=') {
        Some(f) => super::xlsx_tables::add_prefixes(f),
        None if v.trim().parse::<f64>().is_ok() => v.trim().to_string(),
        None => format!("\"{}\"", v.replace('"', "\"\"")),
    };
    esc(&f)
}

fn kind(s: &CfStop, last: bool, x14: bool) -> &'static str {
    match s.kind {
        CfKind::Auto if x14 => if last { "autoMax" } else { "autoMin" },
        CfKind::Auto => if last { "max" } else { "min" },
        CfKind::Min => "min",
        CfKind::Max => "max",
        CfKind::Percent => "percent",
        CfKind::Percentile => "percentile",
        CfKind::Formula => "formula",
        CfKind::Number if s.value.trim().parse::<f64>().is_err() => "formula",
        CfKind::Number => "num",
    }
}

fn cfvo(s: &CfStop, last: bool, x14: bool) -> String {
    let p = if x14 { "x14:" } else { "" };
    let mut o = format!("<{}cfvo type=\"{}\"", p, kind(s, last, x14));
    let v = esc(s.value.trim().trim_start_matches('='));
    let plain = matches!(s.kind, CfKind::Auto | CfKind::Min | CfKind::Max);
    if !x14 && !plain {
        let _ = write!(o, " val=\"{}\"", v);
    }
    if !s.at_least {
        o.push_str(" gte=\"0\"");
    }
    if x14 && !plain { o + &format!("><xm:f>{}</xm:f></x14:cfvo>", v) } else { o + "/>" }
}

fn color(tag: &str, c: u32) -> String {
    format!("<{} rgb=\"FF{:06X}\"/>", tag, c)
}

/// A rule for the ordinary part of the sheet, and for the extension newer versions read.
fn rule_xml(i: &CfItem, priority: usize, dxf: &str, id: &str) -> (String, String) {
    let base = base_of(&i.ranges);
    let first = format!("{}{}", col_to_letters(base.1), base.0 + 1);
    let head = |t: &str, more: &str| format!("<cfRule type=\"{}\"{} priority=\"{}\"{}{}", t, dxf, priority, if i.stop_if_true { " stopIfTrue=\"1\"" } else { "" }, more);
    let f = |t: &str| format!("<formula>{}</formula>", t);
    let says = || f(&esc(&super::xlsx_tables::add_prefixes(&as_formula(&i.rule, &first, "").unwrap_or_default())));
    let full = |t: &str, more: &str, body: String| if body.is_empty() { head(t, more) + "/>" } else { head(t, more) + ">" + &body + "</cfRule>" };
    let ext_id = format!("<extLst><ext uri=\"{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}\" xmlns:x14=\"{}\"><x14:id>{}</x14:id></ext></extLst>", X14, id);
    let main = match &i.rule {
        CfRule::CellIs { op, v1, v2 } => {
            let name = match op.as_str() {
                ">" => "greaterThan",
                "<" => "lessThan",
                ">=" => "greaterThanOrEqual",
                "<=" => "lessThanOrEqual",
                "=" => "equal",
                "<>" => "notEqual",
                "between" => "between",
                _ => "notBetween",
            };
            let two = op.contains("between");
            full("cellIs", &format!(" operator=\"{}\"", name), f(&value(v1)) + &if two { f(&value(v2)) } else { String::new() })
        }
        CfRule::TextContains(t) | CfRule::TextNotContains(t) | CfRule::BeginsWith(t) | CfRule::EndsWith(t) => {
            let (ty, op) = match &i.rule {
                CfRule::TextContains(_) => ("containsText", "containsText"),
                CfRule::TextNotContains(_) => ("notContainsText", "notContains"),
                CfRule::BeginsWith(_) => ("beginsWith", "beginsWith"),
                _ => ("endsWith", "endsWith"),
            };
            let text = if t.starts_with('=') { String::new() } else { format!(" text=\"{}\"", esc(t)) };
            full(ty, &format!(" operator=\"{}\"{}", op, text), says())
        }
        CfRule::Date(p) => full("timePeriod", &format!(" timePeriod=\"{}\"", p), says()),
        CfRule::Duplicate => full("duplicateValues", "", String::new()),
        CfRule::Unique => full("uniqueValues", "", String::new()),
        CfRule::Top { n, percent, bottom } => full("top10", &format!("{}{} rank=\"{}\"", if *percent { " percent=\"1\"" } else { "" }, if *bottom { " bottom=\"1\"" } else { "" }, n), String::new()),
        CfRule::Average { above, equal, std } => {
            let mut a = String::new();
            if !above {
                a.push_str(" aboveAverage=\"0\"");
            }
            if *equal {
                a.push_str(" equalAverage=\"1\"");
            }
            if *std > 0 {
                let _ = write!(a, " stdDev=\"{}\"", std);
            }
            full("aboveAverage", &a, String::new())
        }
        CfRule::Blanks => full("containsBlanks", "", says()),
        CfRule::NoBlanks => full("notContainsBlanks", "", says()),
        CfRule::Errors => full("containsErrors", "", says()),
        CfRule::NoErrors => full("notContainsErrors", "", says()),
        CfRule::Formula(_) => full("expression", "", says()),
        CfRule::ColorScale2 { .. } | CfRule::ColorScale3 { .. } | CfRule::ColorScale { .. } => {
            let s = crate::condfmt::scale_stops(&i.rule);
            let n = s.len();
            full("colorScale", "", format!("<colorScale>{}{}</colorScale>", s.iter().enumerate().map(|(k, x)| cfvo(x, k + 1 == n, false)).collect::<String>(), s.iter().map(|x| color("color", x.color)).collect::<String>()))
        }
        CfRule::DataBar(b) => {
            let body = format!("<dataBar{}>{}{}{}</dataBar>{}", if b.show_value { "" } else { " showValue=\"0\"" }, cfvo(&b.min, false, false), cfvo(&b.max, true, false), color("color", b.color), ext_id);
            let mut o = format!("<x14:cfRule type=\"dataBar\" id=\"{}\"><x14:dataBar minLength=\"0\" maxLength=\"100\"", id);
            for (on, a) in [
                (!b.show_value, " showValue=\"0\""),
                (b.border.is_some(), " border=\"1\""),
                (!b.gradient, " gradient=\"0\""),
                (b.direction == 1, " direction=\"leftToRight\""),
                (b.direction == 2, " direction=\"rightToLeft\""),
                (b.neg_color.is_none(), " negativeBarColorSameAsPositive=\"1\""),
                (b.border.is_some() && b.neg_border.is_some(), " negativeBarBorderColorSameAsPositive=\"0\""),
                (b.axis == 1, " axisPosition=\"middle\""),
                (b.axis == 2, " axisPosition=\"none\""),
            ] {
                if on {
                    o.push_str(a);
                }
            }
            o.push('>');
            o += &(cfvo(&b.min, false, true) + &cfvo(&b.max, true, true));
            for (c, t) in [(b.border, "x14:borderColor"), (b.neg_color, "x14:negativeFillColor"), (b.border.and(b.neg_border), "x14:negativeBorderColor"), ((b.axis != 2).then_some(b.axis_color), "x14:axisColor")] {
                if let Some(c) = c {
                    o += &color(t, c);
                }
            }
            return (full("dataBar", "", body), o + "</x14:dataBar></x14:cfRule>");
        }
        CfRule::IconSet { set, stops, reverse, show_value, icons } => {
            let new = icons.is_some() || matches!(set.as_str(), "3Stars" | "3Triangles" | "5Boxes");
            let attrs = format!(
                "{}{}{}",
                if set == "3TrafficLights1" { String::new() } else { format!(" iconSet=\"{}\"", esc(set)) },
                if *show_value { "" } else { " showValue=\"0\"" },
                if *reverse && icons.is_none() { " reverse=\"1\"" } else { "" }
            );
            if !new {
                full("iconSet", "", format!("<iconSet{}>{}</iconSet>", attrs, stops.iter().map(|s| cfvo(s, false, false)).collect::<String>()))
            } else {
                let mut o = format!("<x14:cfRule type=\"iconSet\" priority=\"{}\"{} id=\"{}\"><x14:iconSet{}{}>", priority, if i.stop_if_true { " stopIfTrue=\"1\"" } else { "" }, id, attrs, if icons.is_some() { " custom=\"1\"" } else { "" });
                o += &stops.iter().map(|s| cfvo(s, false, true)).collect::<String>();
                for x in icons.iter().flat_map(|v| if *reverse { v.iter().rev().collect::<Vec<_>>() } else { v.iter().collect() }) {
                    let (s, k) = x.clone().unwrap_or(("NoIcons".into(), 0));
                    let _ = write!(o, "<x14:cfIcon iconSet=\"{}\" iconId=\"{}\"/>", esc(&s), k);
                }
                return (String::new(), o + "</x14:iconSet></x14:cfRule>");
            }
        }
    };
    (main, String::new())
}

/// The rules in their places, and the sheet's extension for them.
pub fn put(xml: String, sh: &Sheet, si: usize) -> (String, String) {
    let all = items(&sh.cond_formats);
    let mut ext = String::new();
    let re = super::xlsx_charts::cached_re(r#"<cfRule type="expression"( dxfId="\d+")?[^>]*><formula>(?:"|&quot;)TABULA:\d+:(\d+)(?:"|&quot;)</formula></cfRule>"#).unwrap();
    let out = re.replace_all(&xml, |c: &regex::Captures| {
        let k: usize = c[2].parse().unwrap_or(0);
        let Some(i) = all.get(k) else { return String::new() };
        let id = format!("{{7AB01A00-{:04X}-4000-8000-{:012X}}}", si + 1, k + 1);
        let (main, more) = rule_xml(i, k + 1, c.get(1).map_or("", |m| m.as_str()), &id);
        if !more.is_empty() {
            let _ = write!(ext, "<x14:conditionalFormatting xmlns:xm=\"{}\">{}<xm:sqref>{}</xm:sqref></x14:conditionalFormatting>", XM, more, sqref(i));
        }
        main
    });
    let empty = super::xlsx_charts::cached_re(r#"<conditionalFormatting sqref="[^"]*"></conditionalFormatting>"#).unwrap();
    let out = empty.replace_all(&out, "").to_string();
    if !ext.is_empty() {
        ext = format!("<ext uri=\"{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}\" xmlns:x14=\"{}\"><x14:conditionalFormattings>{}</x14:conditionalFormattings></ext>", X14, ext);
    }
    (out, ext)
}
