//! Finds what an .xlsx file has that Tabula can't keep, so that it's said before the file is saved
//! over, and Auto Save leaves it alone.

use super::xlsx_charts::{attr, cached_re, elements, read_part, rels_of, unxml};
use crate::workbook::Workbook;
use std::path::Path;

/// Adds to the workbook's list. `outside` is each sheet's XML around its cells, when already unpacked.
pub fn find(path: &Path, wb: &mut Workbook, outside: Option<&[String]>) {
    let Some(mut z) = std::fs::File::open(path).ok().and_then(|f| zip::ZipArchive::new(f).ok()) else { return };
    let Some(book) = read_part(&mut z, "xl/workbook.xml") else { return };
    let rels = rels_of(&mut z, "xl/workbook.xml");
    let names: Vec<String> = z.file_names().map(|n| n.to_string()).collect();
    let mut found: Vec<(&str, Vec<String>)> = vec![];
    let sheets: Vec<(String, String)> = cached_re(r"<(?:\w+:)?sheet\s[^>]*>").unwrap().find_iter(&book).filter_map(|m| Some((unxml(&attr(m.as_str(), "name")?), rels.get(&attr(m.as_str(), "id")?)?.0.clone()))).collect();
    for (name, part) in sheets {
        let mut has = |what: &'static str| match found.iter_mut().find(|f| f.0 == what) {
            Some(f) if f.1.contains(&name) => {}
            Some(f) => f.1.push(name.clone()),
            None => found.push((what, vec![name.clone()])),
        };
        for (to, ty) in rels_of(&mut z, &part).into_values() {
            match ty.rsplit('/').next().unwrap_or("") {
                "drawing" => {
                    let Some(xml) = read_part(&mut z, &to) else { continue };
                    if xml.contains("/chartex") {
                        has("charts of newer kinds, such as waterfall and treemap,");
                    }
                    // (what older programs show in place of a slicer isn't a shape of its own)
                    let xml = cached_re(r"(?s)<(?:\w+:)?Fallback\b.*?</(?:\w+:)?Fallback>").unwrap().replace_all(&xml, "");
                    // (nor are the empty copies Excel can leave of a note's box, in the colour notes have)
                    let note = |s: &str| s.contains("legacySpreadsheetColorIndex=\"80\"") && !s.contains("txBody");
                    let shape = cached_re(r"(?s)<(?:\w+:)?sp[\s>].*?</(?:\w+:)?sp>").unwrap().find_iter(&xml).any(|m| !note(m.as_str()));
                    if shape || cached_re(r"<(?:\w+:)?(?:pic|cxnSp|grpSp)[\s>]").unwrap().is_match(&xml) {
                        has("pictures or shapes");
                    }
                }
                "image" => has("a background picture"),
                "threadedComment" => has("replies in comments (each conversation becomes a note)"),
                "oleObject" | "package" => has("embedded files"),
                "control" | "ctrlProp" => has("buttons and other controls"),
                "queryTable" => has("the connection to outside data (its cells stay)"),
                _ => {}
            }
        }
        let si = wb.sheet_index(&name);
        let around = match outside.and_then(|o| si.and_then(|i| o.get(i))) {
            Some(x) => Some(x.clone()),
            None => read_part(&mut z, &part),
        };
        let Some(xml) = around else { continue };
        if cached_re(r"<(?:\w+:)?sparklineGroup[\s>]").unwrap().is_match(&xml) {
            has("sparklines");
        }
        if cached_re(r"<(?:\w+:)?scenario\s").unwrap().is_match(&xml) {
            has("scenarios");
        }
        if heading(&xml) {
            has("the header or footer of printed pages");
        }
    }
    let mut out: Vec<String> = found
        .into_iter()
        .map(|(what, on)| match on.as_slice() {
            [a] => format!("{} on '{}'", what, a),
            [a, b] => format!("{} on '{}' and '{}'", what, a, b),
            [a, ..] => format!("{} on '{}' and {} other sheets", what, a, on.len() - 1),
            [] => what.to_string(),
        })
        .collect();
    if names.iter().any(|n| n.ends_with("vbaProject.bin")) {
        out.push("macros".into());
    }
    wb.lost.extend(out);
}

/// Whether a sheet's pages have a header or footer that's more than the page numbers Tabula gives them.
fn heading(xml: &str) -> bool {
    ["oddHeader", "evenHeader", "firstHeader", "oddFooter", "evenFooter", "firstFooter"].iter().any(|tag| {
        elements(xml, tag).into_iter().any(|t| {
            let t = unxml(t);
            // without its fonts, sizes, colours and places
            let plain = cached_re(r#"&"[^"]*"|&K[0-9A-Fa-f]{6}|&\d+|&[LCRBIUESXY]"#).unwrap().replace_all(&t, "");
            let plain = plain.trim();
            // (a lone sheet name above is what LibreOffice gives every sheet unless told otherwise)
            let usual = plain.is_empty() || matches!(plain, "Page &P" | "Page &P of &N" | "&P" | "&P of &N" | "&P/&N") || plain == "&A" && tag.ends_with("Header");
            !usual
        })
    })
}

#[cfg(test)]
mod tests {
    #[test]
    fn headings_of_ones_own() {
        let x = |h: &str, f: &str| format!("<headerFooter><oddHeader>{}</oddHeader><oddFooter>{}</oddFooter></headerFooter>", h, f);
        assert!(!super::heading(&x("", "&amp;CPage &amp;P of &amp;N")));
        assert!(!super::heading(&x("&amp;C&amp;&quot;Times New Roman,Regular&quot;&amp;12&amp;A", "&amp;C&amp;&quot;Times New Roman,Regular&quot;&amp;12Page &amp;P")));
        assert!(super::heading(&x("&amp;LBelcher &amp;&amp; Co", "")) && super::heading(&x("", "&amp;RDraft")));
    }
}
