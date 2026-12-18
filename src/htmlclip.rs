//! Pasting from other programs: an HTML table (copied from Word, LibreOffice, a web page, or
//! Google Sheets) or tab-separated text, turned into a grid of cells, and the HTML Tabula puts
//! on the clipboard so its cells paste into those programs as a table.

/// One pasted cell, with the formatting worth keeping.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct PastedCell {
    pub text: String,
    pub bold: bool,
    pub italic: bool,
}

fn decode_entities(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut rest = s;
    while let Some(i) = rest.find('&') {
        out.push_str(&rest[..i]);
        let tail = &rest[i..];
        let end = tail.find(';').filter(|e| *e <= 10);
        let Some(e) = end else {
            out.push('&');
            rest = &tail[1..];
            continue;
        };
        let name = &tail[1..e];
        let ch = match name {
            "amp" => Some('&'),
            "lt" => Some('<'),
            "gt" => Some('>'),
            "quot" => Some('"'),
            "apos" => Some('\''),
            "nbsp" => Some(' '),
            "pound" => Some('£'),
            "euro" => Some('€'),
            "copy" => Some('©'),
            "ndash" => Some('–'),
            "mdash" => Some('—'),
            "hellip" => Some('…'),
            "lsquo" => Some('‘'),
            "rsquo" => Some('’'),
            "ldquo" => Some('“'),
            "rdquo" => Some('”'),
            n if n.starts_with("#x") || n.starts_with("#X") => u32::from_str_radix(&n[2..], 16).ok().and_then(char::from_u32),
            n if n.starts_with('#') => n[1..].parse().ok().and_then(char::from_u32),
            _ => None,
        };
        match ch {
            Some(c) => {
                out.push(c);
                rest = &tail[e + 1..];
            }
            None => {
                out.push('&');
                rest = &tail[1..];
            }
        }
    }
    out.push_str(rest);
    out
}

fn attr<'a>(attrs: &'a str, name: &str) -> Option<&'a str> {
    let lower = attrs.to_ascii_lowercase();
    let mut from = 0;
    while let Some(p) = lower[from..].find(name) {
        let i = from + p;
        let before_ok = i == 0 || !lower.as_bytes()[i - 1].is_ascii_alphanumeric() && lower.as_bytes()[i - 1] != b'-';
        let after = lower[i + name.len()..].trim_start();
        if before_ok && after.starts_with('=') {
            let start = attrs.len() - after.len() + 1;
            let v = attrs[start..].trim_start();
            return Some(if let Some(q) = v.strip_prefix('"') {
                &q[..q.find('"').unwrap_or(q.len())]
            } else if let Some(q) = v.strip_prefix('\'') {
                &q[..q.find('\'').unwrap_or(q.len())]
            } else {
                &v[..v.find(|c: char| c.is_whitespace() || c == '>').unwrap_or(v.len())]
            });
        }
        from = i + name.len();
    }
    None
}

fn style_bold(attrs: &str) -> bool {
    attr(attrs, "style").map(|s| {
        let s = s.to_ascii_lowercase().replace(' ', "");
        s.contains("font-weight:bold") || s.contains("font-weight:700") || s.contains("font-weight:800") || s.contains("font-weight:900")
    }) == Some(true)
}

fn style_italic(attrs: &str) -> bool {
    attr(attrs, "style").map(|s| s.to_ascii_lowercase().replace(' ', "").contains("font-style:italic")) == Some(true)
}

/// HTML collapses runs of white space; a line break or paragraph end becomes a real one.
fn tidy(s: &str) -> String {
    let mut out = String::new();
    let mut space = false;
    for ch in s.chars() {
        if ch == '\u{1}' {
            while out.ends_with(' ') {
                out.pop();
            }
            out.push('\n');
            space = false;
        } else if ch.is_whitespace() {
            space = true;
        } else {
            if space && !out.is_empty() && !out.ends_with('\n') {
                out.push(' ');
            }
            space = false;
            out.push(ch);
        }
    }
    decode_entities(out.trim_matches(|c: char| c == '\n' || c == ' ')).replace('\u{a0}', " ")
}

/// The first table in some HTML, as rows of cells. Merged cells (colspan, rowspan) take up the
/// cells they cover, with the text in the first. None when there's no table.
pub fn parse_html_table(html: &str) -> Option<Vec<Vec<PastedCell>>> {
    let lower = html.to_ascii_lowercase();
    let start = lower.find("<table")?;
    let mut rows: Vec<Vec<Option<PastedCell>>> = vec![];
    // cells still covered by a rowspan from above: (row, col)
    let mut covered: std::collections::HashSet<(usize, usize)> = Default::default();
    let mut depth = 0i32;
    let mut row: Option<usize> = None;
    let mut cell: Option<(usize, usize, usize, usize, bool, bool)> = None; // row, col, colspan, rowspan, bold, italic
    let mut text = String::new();
    let mut bold_depth = 0i32;
    let mut italic_depth = 0i32;
    let mut cell_bold = false;
    let mut cell_italic = false;
    let mut i = start;
    let bytes = html.as_bytes();
    let mut skip_until: Option<&'static str> = None;
    while i < html.len() {
        if bytes[i] == b'<' {
            let Some(rel) = html[i..].find('>') else { break };
            let tag = &html[i + 1..i + rel];
            i += rel + 1;
            if tag.starts_with("!--") {
                // a comment: skip to its end
                if let Some(e) = html[i - rel - 1..].find("-->") {
                    i = i - rel - 1 + e + 3;
                }
                continue;
            }
            let closing = tag.starts_with('/');
            let body = tag.trim_start_matches('/');
            let name_end = body.find(|c: char| c.is_whitespace() || c == '/').unwrap_or(body.len());
            let name = body[..name_end].to_ascii_lowercase();
            let attrs = &body[name_end..];
            if let Some(until) = skip_until {
                if closing && name == until {
                    skip_until = None;
                }
                continue;
            }
            match (name.as_str(), closing) {
                ("style" | "script" | "head", false) => {
                    skip_until = Some(match name.as_str() {
                        "style" => "style",
                        "script" => "script",
                        _ => "head",
                    })
                }
                ("table", false) => depth += 1,
                ("table", true) => {
                    depth -= 1;
                    if depth <= 0 {
                        break;
                    }
                }
                // nested tables are read as text inside the outer cell
                ("tr", false) if depth == 1 => {
                    rows.push(vec![]);
                    row = Some(rows.len() - 1);
                }
                ("td" | "th", false) if depth == 1 => {
                    let r = match row {
                        Some(r) => r,
                        None => {
                            rows.push(vec![]);
                            row = Some(rows.len() - 1);
                            rows.len() - 1
                        }
                    };
                    let mut c = rows[r].len();
                    while covered.contains(&(r, c)) {
                        rows[r].push(None);
                        c += 1;
                    }
                    let span = |n: &str| attr(attrs, n).and_then(|v| v.trim().parse::<usize>().ok()).unwrap_or(1).clamp(1, 1000);
                    cell = Some((r, c, span("colspan"), span("rowspan"), name == "th" || style_bold(attrs), style_italic(attrs)));
                    cell_bold = false;
                    cell_italic = false;
                    text.clear();
                }
                ("td" | "th", true) if depth == 1 => {
                    if let Some((r, c, cs, rs, b, it)) = cell.take() {
                        let pc = PastedCell { text: tidy(&text), bold: b || cell_bold, italic: it || cell_italic };
                        rows[r].push(Some(pc));
                        for _ in 1..cs {
                            rows[r].push(None);
                        }
                        for dr in 1..rs {
                            for dc in 0..cs {
                                covered.insert((r + dr, c + dc));
                            }
                        }
                    }
                }
                ("br", _) | ("p" | "div" | "li" | "h1" | "h2" | "h3" | "h4" | "h5" | "h6", true) if cell.is_some() => text.push('\u{1}'),
                ("b" | "strong", false) => {
                    bold_depth += 1;
                    if cell.is_some() {
                        cell_bold = true;
                    }
                }
                ("b" | "strong", true) => bold_depth -= 1,
                ("i" | "em", false) => {
                    italic_depth += 1;
                    if cell.is_some() {
                        cell_italic = true;
                    }
                }
                ("i" | "em", true) => italic_depth -= 1,
                ("span" | "p" | "font", false) if cell.is_some() => {
                    if style_bold(attrs) {
                        cell_bold = true;
                    }
                    if style_italic(attrs) {
                        cell_italic = true;
                    }
                }
                _ => {}
            }
        } else {
            let next = html[i..].find('<').map(|n| i + n).unwrap_or(html.len());
            if cell.is_some() {
                text.push_str(&html[i..next]);
            }
            i = next;
        }
    }
    let _ = (bold_depth, italic_depth);
    // drop empty trailing rows (Word ends some tables with one)
    while rows.last().map(|r| r.iter().all(|c| c.as_ref().map(|c| c.text.is_empty()).unwrap_or(true))).unwrap_or(false) {
        rows.pop();
    }
    if rows.is_empty() {
        return None;
    }
    Some(rows.into_iter().map(|r| r.into_iter().map(|c| c.unwrap_or_default()).collect()).collect())
}

/// Tab-separated text as rows of fields. A field in double quotes may hold tabs, line breaks
/// and doubled quotes, as Excel and Google Sheets write them.
pub fn parse_tsv(text: &str) -> Vec<Vec<String>> {
    let text = text.strip_suffix('\n').unwrap_or(text);
    let text = text.strip_suffix('\r').unwrap_or(text);
    let mut rows: Vec<Vec<String>> = vec![vec![]];
    let mut field = String::new();
    let mut chars = text.chars().peekable();
    let mut at_start = true;
    let mut quoted = false;
    while let Some(ch) = chars.next() {
        if quoted {
            if ch == '"' {
                if chars.peek() == Some(&'"') {
                    field.push('"');
                    chars.next();
                } else {
                    quoted = false;
                }
            } else {
                field.push(ch);
            }
            continue;
        }
        match ch {
            '"' if at_start => {
                // only a field that is wholly quoted counts as quoted
                quoted = true;
                at_start = false;
            }
            '\t' => {
                rows.last_mut().unwrap().push(std::mem::take(&mut field));
                at_start = true;
            }
            '\r' if chars.peek() == Some(&'\n') => {}
            '\n' | '\r' => {
                rows.last_mut().unwrap().push(std::mem::take(&mut field));
                rows.push(vec![]);
                at_start = true;
            }
            c => {
                field.push(c);
                at_start = false;
            }
        }
    }
    if quoted {
        // an opening quote with no closing one: just text, split plainly
        return text.split('\n').map(|l| l.strip_suffix('\r').unwrap_or(l).split('\t').map(|f| f.to_string()).collect()).collect();
    }
    rows.last_mut().unwrap().push(field);
    rows
}

fn esc(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;").replace('\n', "<br>")
}

/// An HTML table of text, for the clipboard, so copied cells paste into word processors and
/// web editors as a table.
pub fn html_table(rows: &[Vec<(String, bool, bool)>]) -> String {
    let mut s = String::from("<html><body><table border=\"1\" cellspacing=\"0\" style=\"border-collapse:collapse\">");
    for r in rows {
        s.push_str("<tr>");
        for (t, b, i) in r {
            let mut v = esc(t);
            if *b {
                v = format!("<b>{}</b>", v);
            }
            if *i {
                v = format!("<i>{}</i>", v);
            }
            s.push_str(&format!("<td>{}</td>", v));
        }
        s.push_str("</tr>");
    }
    s.push_str("</table></body></html>");
    s
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn word_style_table() {
        let html = r#"<html><head><style>p{margin:0}</style></head><body>
<table class=MsoTableGrid border=1><tr><td><p><b>Region</b></p></td><td><p class=x><b>Sales</b></p></td></tr>
<tr><td><p>North&nbsp;East</p></td><td><p>1,234.50</p></td></tr>
<tr><td colspan="2"><p>Total line</p><p>second</p></td></tr></table></body></html>"#;
        let t = parse_html_table(html).unwrap();
        assert_eq!(t.len(), 3);
        assert_eq!(t[0][0], PastedCell { text: "Region".into(), bold: true, italic: false });
        assert_eq!(t[1][0].text, "North East");
        assert_eq!(t[1][1].text, "1,234.50");
        assert_eq!(t[2][0].text, "Total line\nsecond");
        assert_eq!(t[2].len(), 2);
    }

    #[test]
    fn rowspans_and_headers() {
        let html = "<table><tr><th>A</th><th>B</th></tr><tr><td rowspan=2>x</td><td>1</td></tr><tr><td>2</td></tr></table>";
        let t = parse_html_table(html).unwrap();
        assert!(t[0][0].bold);
        assert_eq!(t[2][0].text, "");
        assert_eq!(t[2][1].text, "2");
    }

    #[test]
    fn quoted_tsv() {
        let t = parse_tsv("a\t\"two\nlines\"\tc\r\n1\t\"say \"\"hi\"\"\"\t3\n");
        assert_eq!(t, vec![vec!["a", "two\nlines", "c"], vec!["1", "say \"hi\"", "3"]]);
        assert_eq!(parse_tsv("5\" wide\tx"), vec![vec!["5\" wide", "x"]]);
        assert_eq!(parse_tsv("\"open\tb\nc\td"), vec![vec!["\"open", "b"], vec!["c", "d"]]);
    }
}
