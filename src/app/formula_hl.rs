//! While a formula is being edited, each reference in it gets a colour (as in Excel): the
//! reference is drawn in that colour in the editor and the cells it refers to are outlined
//! and tinted in the same colour on the sheet.

use super::App;
use crate::State;
use slint::ComponentHandle;
use tabula::address::Range;
use tabula::formula::parser::{TokKind, tokenize};

/// Excel's reference colours, in order of appearance.
pub const REF_COLOURS: [u32; 8] = [0x2F64D8, 0xD9302C, 0x7B3FBF, 0x1E8E3E, 0xC26100, 0xB0189E, 0x0E8A8A, 0x8A6D00];

#[derive(Clone, Debug, PartialEq)]
pub struct RefSpan {
    pub start: usize,
    pub end: usize,
    pub colour: u32,
    /// Sheet the reference points to (None: another workbook or unknown sheet).
    pub sheet: Option<usize>,
    pub range: Range,
}

/// References in formula text (with its leading '='), each with its colour. Text that doesn't
/// parse yet (an unfinished string, say) is read up to where it can be.
pub fn ref_spans(text: &str, wb: &tabula::workbook::Workbook, own_sheet: usize) -> Vec<RefSpan> {
    let Some(body) = text.strip_prefix('=') else { return vec![] };
    let toks = match tokenize(body) {
        Ok(t) => t,
        Err(_) => match tokenize(&format!("{}\"", body)) {
            Ok(t) => t,
            Err(_) => return vec![],
        },
    };
    let mut keys: Vec<String> = Vec::new();
    let mut out = Vec::new();
    for t in toks {
        if t.end > body.len() {
            continue;
        }
        let (sheet, range) = match &t.kind {
            TokKind::Ref(r) if !r.invalid => (
                match &r.sheet {
                    None => Some(own_sheet),
                    Some(n) if n.contains('[') => None,
                    Some(n) => wb.sheet_index(n),
                },
                r.range(),
            ),
            // a name that stands for cells
            TokKind::Name(n) => match tabula::names::area(wb, own_sheet, n) {
                Some((s, r)) => (Some(s), r),
                None => continue,
            },
            _ => continue,
        };
        // the same reference written twice gets the same colour
        let key = body[t.start..t.end].replace('$', "").to_lowercase();
        let i = match keys.iter().position(|k| *k == key) {
            Some(i) => i,
            None => {
                keys.push(key);
                keys.len() - 1
            }
        };
        out.push(RefSpan { start: t.start + 1, end: t.end + 1, colour: REF_COLOURS[i % REF_COLOURS.len()], sheet, range });
    }
    out
}

/// Escape text for Slint's markdown so it shows exactly as typed.
pub fn md_escape(s: &str, out: &mut String) {
    let mut line_start = out.is_empty() || out.ends_with('\n');
    for ch in s.chars() {
        match ch {
            '\n' => {
                // a backslash at the end of a line keeps the line break
                out.push_str("\\\n");
                line_start = true;
                continue;
            }
            ' ' if line_start => out.push('\u{a0}'),
            c if c.is_ascii_punctuation() => {
                out.push('\\');
                out.push(c);
            }
            c => out.push(c),
        }
        line_start = false;
    }
}

/// The formula as markdown with each reference coloured.
pub fn styled_markdown(text: &str, spans: &[RefSpan]) -> String {
    let mut md = String::new();
    let mut pos = 0;
    for s in spans {
        if s.start < pos || s.end > text.len() {
            continue;
        }
        md_escape(&text[pos..s.start], &mut md);
        md.push_str(&format!("<font color=\"#{:06x}\">", s.colour));
        md_escape(&text[s.start..s.end], &mut md);
        md.push_str("</font>");
        pos = s.end;
    }
    md_escape(&text[pos..], &mut md);
    md
}

impl App {
    /// Update the coloured formula text and the reference outlines for the current edit.
    pub fn update_formula_highlight(&mut self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        self.formula_refs.clear();
        let Some(e) = self.edit.clone() else {
            st.set_edit_styled_on(false);
            return;
        };
        let text = st.get_edit_text().to_string();
        if !text.starts_with('=') {
            st.set_edit_styled_on(false);
            return;
        }
        let spans = ref_spans(&text, &self.wb, e.sheet);
        if spans.is_empty() {
            st.set_edit_styled_on(false);
            return;
        }
        match slint::StyledText::from_markdown(&styled_markdown(&text, &spans)) {
            Ok(t) => {
                st.set_edit_styled(t);
                st.set_edit_styled_on(true);
            }
            Err(_) => st.set_edit_styled_on(false),
        }
        self.formula_refs = spans;
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn colours_and_markdown() {
        let wb = tabula::workbook::Workbook::new();
        let t = "=(SUMIFS(F:F,$R:$R,$B60)*1000)/$C60+B60+'Sheet1'!A1";
        let s = ref_spans(t, &wb, 0);
        let texts: Vec<&str> = s.iter().map(|x| &t[x.start..x.end]).collect();
        assert_eq!(texts, vec!["F:F", "$R:$R", "$B60", "$C60", "B60", "'Sheet1'!A1"]);
        // B60 and $B60 are the same reference: same colour
        assert_eq!(s[2].colour, s[4].colour);
        assert_ne!(s[0].colour, s[1].colour);
        let md = styled_markdown(t, &s);
        assert!(md.starts_with("\\=\\(SUMIFS\\(<font color=\"#2f64d8\">F\\:F</font>"));
        assert!(slint::StyledText::from_markdown(&md).is_ok());
        // unfinished string while typing
        assert_eq!(ref_spans("=A1&\"ab", &wb, 0).len(), 1);
    }
}
