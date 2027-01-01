//! Tables in .xlsx files (xl/tables/table1.xml and so on), and the table styles they use.

use super::xlsx_charts::{read_part, rels_of};
use super::xlsx_styles::parse_xml;
use crate::address::parse_range;
use crate::formula::parser::Expr;
use crate::tables::{Part, Table, TableColumn, TableStyle, from_file, to_file};
use crate::value::Value;
use crate::workbook::*;
use std::fmt::Write as _;
use std::path::Path;

fn esc(s: &str) -> String {
    let mut o = String::new();
    for c in s.chars() {
        match c {
            '<' => o.push_str("&lt;"),
            '>' => o.push_str("&gt;"),
            '&' => o.push_str("&amp;"),
            '"' => o.push_str("&quot;"),
            c => o.push(c),
        }
    }
    o
}

/// A heading as an attribute, where line breaks are spelt out.
fn heading(s: &str) -> String {
    esc(s).replace('\r', "_x000d_").replace('\n', "_x000a_").replace('\t', "_x0009_")
}

/// Totals row functions by the number SUBTOTAL has for them.
const TOTALS: [(&str, u32); 8] = [("average", 101), ("countNums", 102), ("count", 103), ("max", 104), ("min", 105), ("stdDev", 107), ("sum", 109), ("var", 110)];

/// A table from its XML, with its filter still to be applied.
pub fn parse(xml: &[u8]) -> Option<(Table, Option<super::xlsx_styles::Node>)> {
    let doc = parse_xml(xml)?;
    let n = doc.kid("table")?;
    let range = parse_range(n.get("ref")?)?;
    let name = n.get("displayName").or(n.get("name"))?.to_string();
    let header = n.num::<u32>("headerRowCount").unwrap_or(1) > 0;
    let totals = n.num::<u32>("totalsRowCount").unwrap_or(0) > 0;
    let mut columns: Vec<TableColumn> = n
        .kid("tableColumns")
        .map(|c| c.all("tableColumn").map(|c| TableColumn { name: super::xlsx_fast::decode_x(c.get("name").unwrap_or("").to_string()), formula: c.kid("calculatedColumnFormula").filter(|f| !f.on("array", false)).map(|f| from_file(f.text.trim_start_matches('='), Some(&name))), ..Default::default() }).collect())
        .unwrap_or_default();
    if range.rows() <= header as u32 + totals as u32 {
        return None;
    }
    columns.resize_with(range.cols() as usize, TableColumn::default);
    let st = n.kid("tableStyleInfo");
    let on = |a: &str| st.is_some_and(|s| s.on(a, false));
    let mut t = Table {
        name,
        range,
        header,
        totals,
        columns,
        style: st.and_then(|s| s.get("name")).map(|s| s.to_string()),
        first_col: on("showFirstColumn"),
        last_col: on("showLastColumn"),
        row_stripes: on("showRowStripes"),
        col_stripes: on("showColumnStripes"),
        filter: None,
    };
    let f = n.kid("autoFilter").filter(|_| header).cloned();
    if f.is_some() {
        t.filter = Some(AutoFilter { range: t.without_totals(), filters: Default::default() });
    }
    Some((t, f))
}

/// Reads every sheet's tables, once the cells are in place.
pub fn read(path: &Path, wb: &mut Workbook) {
    let Some(mut z) = std::fs::File::open(path).ok().and_then(|f| zip::ZipArchive::new(f).ok()) else { return };
    if !z.file_names().any(|n| n.contains("tables/")) {
        return;
    }
    let Some(list) = super::xlsx_extra::sheet_parts(&mut z) else { return };
    for (name, part) in list {
        let Some(si) = wb.sheet_index(&name) else { continue };
        let mut parts: Vec<String> = rels_of(&mut z, &part).into_values().filter(|(_, ty)| ty.ends_with("/table")).map(|x| x.0).collect();
        parts.sort();
        for p in parts {
            let Some((t, filter)) = read_part(&mut z, &p).and_then(|x| parse(x.as_bytes())) else { continue };
            let range = t.without_totals();
            wb.sheets[si].tables.push(t);
            if let Some(n) = filter {
                let filters = super::xlsx_filters::apply(wb, si, range, &n);
                if let Some(f) = wb.sheets[si].tables.last_mut().and_then(|t| t.filter.as_mut()) {
                    f.filters = filters;
                }
            }
        }
        wb.sheets[si].tables.sort_by_key(|t| (t.range.r1, t.range.c1));
        display_formulas(wb, si);
    }
    if !crate::tables::any(wb) {
        return;
    }
    if let Some(x) = read_part(&mut z, "xl/styles.xml").filter(|x| x.contains("<tableStyle ")) {
        wb.table_styles = super::xlsx_styles::read_table_styles(x.as_bytes(), wb.theme.as_ref().map(|t| t.xml.as_slice()));
    }
}

/// Files say Sales[[#This Row],[Amount]]; inside the table that shows as [@Amount].
fn display_formulas(wb: &mut Workbook, si: usize) {
    let sh = &wb.sheets[si];
    let mut new = vec![];
    for (k, c) in sh.cells.iter() {
        let Some(f) = c.formula.as_deref().filter(|f| f.contains('[')) else { continue };
        let g = from_file(f, sh.table_at(k.0, k.1).map(|t| t.name.as_str()));
        if g != f {
            new.push((*k, g));
        }
    }
    for (k, g) in new {
        if let Some(c) = wb.sheets[si].cells.get_mut(&k) {
            c.ast = crate::formula::parse(&g).ok().map(std::sync::Arc::new);
            c.formula = Some(g);
        }
    }
}

/// A table as its file part. `filters` is the filterColumn elements of its filter.
pub fn table_xml(wb: &Workbook, si: usize, t: &Table, id: usize, filters: &str) -> String {
    let sh = &wb.sheets[si];
    let mut o = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"{}\" name=\"{1}\" displayName=\"{1}\" ref=\"{2}\"{3}{4}>",
        id,
        esc(&t.name),
        t.range.to_a1(),
        if t.header { "" } else { " headerRowCount=\"0\"" },
        if t.totals { " totalsRowCount=\"1\"" } else { " totalsRowShown=\"0\"" },
    );
    if t.filter.is_some() {
        let _ = write!(o, "<autoFilter ref=\"{}\"{}", t.without_totals().to_a1(), if filters.is_empty() { "/>".to_string() } else { format!(">{}</autoFilter>", filters) });
    }
    let _ = write!(o, "<tableColumns count=\"{}\">", t.columns.len());
    let d = t.data();
    for (i, c) in t.columns.iter().enumerate() {
        let col = t.range.c1 + i as u32;
        let _ = write!(o, "<tableColumn id=\"{}\" name=\"{}\"", i + 1, heading(&c.name));
        let mut inner = String::new();
        if let Some(f) = &c.formula {
            let f = add_prefixes(&to_file(wb, si, d.r1, col, f));
            let _ = write!(inner, "<calculatedColumnFormula>{}</calculatedColumnFormula>", esc(&f));
        }
        if let Some(cell) = sh.get(t.range.r2, col).filter(|_| t.totals) {
            // SUBTOTAL(109,[Amount]) in that column is Excel's "sum"
            let known = match cell.ast.as_deref() {
                Some(Expr::Func(n, a)) if n == "SUBTOTAL" => match a.as_slice() {
                    [Expr::Num(k), Expr::Table(r)] if r.c1.as_deref() == Some(c.name.as_str()) && r.c2.is_none() && !(r.all || r.headers || r.totals || r.this_row) => TOTALS.iter().find(|x| x.1 as f64 == *k).map(|x| x.0),
                    _ => None,
                },
                _ => None,
            };
            match (&cell.formula, known, &cell.value) {
                (Some(_), Some(k), _) => {
                    let _ = write!(o, " totalsRowFunction=\"{}\"", k);
                }
                (Some(f), None, _) => {
                    o.push_str(" totalsRowFunction=\"custom\"");
                    let _ = write!(inner, "<totalsRowFormula>{}</totalsRowFormula>", esc(&add_prefixes(&to_file(wb, si, t.range.r2, col, f))));
                }
                (None, _, Value::Text(x)) => {
                    let _ = write!(o, " totalsRowLabel=\"{}\"", heading(x));
                }
                _ => {}
            }
        }
        if inner.is_empty() { o.push_str("/>") } else { let _ = write!(o, ">{}</tableColumn>", inner); }
    }
    o.push_str("</tableColumns>");
    let b = |x: bool| x as u8;
    let _ = write!(
        o,
        "<tableStyleInfo{} showFirstColumn=\"{}\" showLastColumn=\"{}\" showRowStripes=\"{}\" showColumnStripes=\"{}\"/></table>",
        t.style.as_ref().map(|s| format!(" name=\"{}\"", esc(s))).unwrap_or_default(),
        b(t.first_col),
        b(t.last_col),
        b(t.row_stripes),
        b(t.col_stripes)
    );
    o
}

/// Functions newer than Excel 2007 are stored with a prefix.
pub fn add_prefixes(f: &str) -> String {
    use crate::formula::parser::{TokKind, tokenize};
    let Ok(toks) = tokenize(f) else { return f.to_string() };
    let mut out = String::with_capacity(f.len());
    let mut last = 0;
    // names given to things inside LET and LAMBDA
    let lets = toks.iter().any(|t| matches!(&t.kind, TokKind::Func(n) if n == "LET" || n == "LAMBDA"));
    let own: Vec<String> = if lets { crate::formula::parse(f).map(|e| own_names(&e)).unwrap_or_default() } else { vec![] };
    let is_own = |n: &str| own.iter().any(|o| o.eq_ignore_ascii_case(n));
    let takes_functions = toks.iter().any(|t| matches!(&t.kind, TokKind::Func(n) if n == "GROUPBY" || n == "LET" || n == "LAMBDA") || matches!(&t.kind, TokKind::Func(n) if is_own(n)));
    for t in toks {
        if let TokKind::Name(n) = &t.kind {
            let up = n.to_ascii_uppercase();
            let p = if is_own(n) {
                "_xlpm."
            } else if takes_functions && crate::formula::functions::FUNCTION_NAMES.contains(&up.as_str()) {
                "_xleta."
            } else {
                continue;
            };
            out.push_str(&f[last..t.start]);
            out.push_str(p);
            out.push_str(if p == "_xleta." { &up } else { n });
            last = t.end;
        }
        if let TokKind::Func(n) = &t.kind {
            if is_own(n) {
                out.push_str(&f[last..t.start]);
                out.push_str("_xlpm.");
                last = t.start;
            } else if crate::formula::functions::FUTURE_FUNCTIONS.contains(&n.as_str()) {
                out.push_str(&f[last..t.start]);
                let _ = write!(out, "_xlfn.{}{}(", if matches!(n.as_str(), "FILTER" | "SORT") { "_xlws." } else { "" }, n);
                last = t.end;
            }
        }
    }
    out.push_str(&f[last..]);
    out
}

fn own_names(e: &crate::formula::Expr) -> Vec<String> {
    use crate::formula::Expr as E;
    let mut out = vec![];
    fn go(e: &E, out: &mut Vec<String>) {
        match e {
            E::Func(n, a) => {
                let named: Vec<&E> = match n.as_str() {
                    "LAMBDA" => a.iter().rev().skip(1).collect(),
                    "LET" if a.len() > 2 => a[..a.len() - 1].iter().step_by(2).collect(),
                    _ => vec![],
                };
                out.extend(named.iter().filter_map(|x| if let E::Name(n) = x { Some(n.clone()) } else { None }));
                a.iter().for_each(|x| go(x, out));
            }
            E::Call(f, a) => {
                go(f, out);
                a.iter().for_each(|x| go(x, out));
            }
            E::Neg(x) | E::Pct(x) => go(x, out),
            E::Bin(_, a, b) | E::Range(a, b) => {
                go(a, out);
                go(b, out);
            }
            _ => {}
        }
    }
    go(e, &mut out);
    out
}

/// A file's formula as Excel shows it: without the prefixes of newer functions, of LET and
/// LAMBDA's names and of functions given to GROUPBY.
pub fn strip_prefixes(f: &str) -> std::borrow::Cow<'_, str> {
    if !f.contains("_xl") {
        return f.into();
    }
    use crate::formula::parser::{TokKind, tokenize};
    let Ok(toks) = tokenize(f) else { return f.into() };
    let mut out = String::with_capacity(f.len());
    let mut last = 0;
    for t in toks {
        if !matches!(t.kind, TokKind::Func(_) | TokKind::Name(_)) {
            continue;
        }
        let src = &f[t.start..t.end];
        let mut bare = src;
        while let Some(r) = ["_xlfn.", "_xlws.", "_xlpm.", "_xleta."].iter().find_map(|p| bare.strip_prefix(p)) {
            bare = r;
        }
        // these stand for signs (F2# and @), which aren't functions to the reader
        if bare.len() < src.len() && !matches!(bare, "ANCHORARRAY(" | "SINGLE(") {
            out.push_str(&f[last..t.start]);
            out.push_str(bare);
            last = t.end;
        }
    }
    out.push_str(&f[last..]);
    out.into()
}

/// A custom table style's formats (added to `dxfs`, numbered from `first`) and its element.
pub fn style_xml(s: &TableStyle, first: usize, dxfs: &mut Vec<String>) -> String {
    let mut items = String::new();
    let mut n = 0;
    let [r1, r2] = s.rows;
    let [c1, c2] = s.cols;
    for (kind, p) in [("wholeTable", s.whole), ("headerRow", s.header), ("totalRow", s.totals), ("firstColumn", s.first_col), ("lastColumn", s.last_col), ("firstRowStripe", r1), ("secondRowStripe", r2), ("firstColumnStripe", c1), ("secondColumnStripe", c2)] {
        let Some(p) = p else { continue };
        n += 1;
        dxfs.push(part_xml(&p));
        let _ = write!(items, "<tableStyleElement type=\"{}\"{} dxfId=\"{}\"/>", kind, if p.size > 1 { format!(" size=\"{}\"", p.size) } else { String::new() }, first + dxfs.len() - 1);
    }
    format!("<tableStyle name=\"{}\" pivot=\"0\" count=\"{}\">{}</tableStyle>", esc(&s.name), n, items)
}

fn part_xml(p: &Part) -> String {
    let mut o = String::from("<dxf>");
    if p.bold || p.italic || p.font_color.is_some() {
        let _ = write!(o, "<font>{}{}{}</font>", if p.bold { "<b/>" } else { "" }, if p.italic { "<i/>" } else { "" }, p.font_color.map(|c| format!("<color rgb=\"FF{:06X}\"/>", c)).unwrap_or_default());
    }
    if let Some(c) = p.fill {
        let _ = write!(o, "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF{0:06X}\"/><bgColor rgb=\"FF{0:06X}\"/></patternFill></fill>", c);
    }
    if p.borders.iter().any(|b| b.style != BorderStyle::None) {
        o.push_str("<border>");
        for (b, side) in p.borders.iter().zip(["left", "right", "top", "bottom", "vertical", "horizontal"]) {
            if b.style != BorderStyle::None {
                let _ = write!(o, "<{0} style=\"{1}\"><color rgb=\"FF{2:06X}\"/></{0}>", side, super::xlsx_styles::border_name(b.style), b.color);
            }
        }
        o.push_str("</border>");
    }
    o.push_str("</dxf>");
    o
}
