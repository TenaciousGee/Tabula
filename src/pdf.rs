//! A small PDF writer for printed pages: filled rectangles, lines, paths and text in embedded
//! TrueType fonts (so printouts use exactly the fonts shown on screen).

use std::collections::{BTreeMap, BTreeSet};
use std::io::Write;

use crate::fonts::{self, FontId};
use crate::print::{Page, Prim};

fn deflate(data: &[u8]) -> Vec<u8> {
    let mut e = flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::default());
    e.write_all(data).unwrap();
    e.finish().unwrap()
}

fn rgb(c: u32) -> String {
    format!("{:.3} {:.3} {:.3}", ((c >> 16) & 255) as f32 / 255.0, ((c >> 8) & 255) as f32 / 255.0, (c & 255) as f32 / 255.0)
}

struct Writer {
    buf: Vec<u8>,
    offsets: Vec<usize>,
}

impl Writer {
    fn obj(&mut self, n: usize, body: &[u8]) {
        while self.offsets.len() <= n {
            self.offsets.push(0);
        }
        self.offsets[n] = self.buf.len();
        self.buf.extend_from_slice(format!("{} 0 obj\n", n).as_bytes());
        self.buf.extend_from_slice(body);
        self.buf.extend_from_slice(b"\nendobj\n");
    }
    fn stream(&mut self, n: usize, dict: &str, data: &[u8]) {
        let z = deflate(data);
        let mut body = format!("<< {} /Length {} /Filter /FlateDecode >>\nstream\n", dict, z.len()).into_bytes();
        body.extend_from_slice(&z);
        body.extend_from_slice(b"\nendstream");
        self.obj(n, &body);
    }
}

/// Convert an SVG-style path (M/L/C/Z with absolute coordinates) to PDF operators, flipping y.
fn path_ops(d: &str, page_h: f32) -> String {
    let mut out = String::new();
    let (mut cmd, mut nums) = ("M", Vec::<f32>::new());
    for t in d.split_whitespace() {
        match t {
            "M" | "L" | "C" => {
                cmd = t;
                nums.clear();
            }
            "Z" | "z" => out.push_str("h\n"),
            _ => {
                let Ok(n) = t.parse::<f32>() else { continue };
                nums.push(if nums.len() % 2 == 1 { page_h - n } else { n });
                if nums.len() == if cmd == "C" { 6 } else { 2 } {
                    for n in nums.drain(..) {
                        out.push_str(&format!("{:.2} ", n));
                    }
                    out.push_str(match cmd {
                        "M" => "m\n",
                        "C" => "c\n",
                        _ => "l\n",
                    });
                    if cmd == "M" {
                        cmd = "L";
                    }
                }
            }
        }
    }
    out
}

/// Write pages as a PDF document.
pub fn write(pages: &[Page], title: &str) -> Vec<u8> {
    // glyphs used per font
    let mut used: BTreeMap<FontId, BTreeSet<(u16, char)>> = BTreeMap::new();
    for p in pages {
        for prim in &p.prims {
            if let Prim::Text { text, font, .. } = prim {
                let f = fonts::get(*font);
                let e = used.entry(*font).or_default();
                for ch in text.chars() {
                    e.insert((f.glyph(ch), ch));
                }
            }
        }
    }
    let font_ids: Vec<FontId> = used.keys().copied().collect();
    let res_name = |id: FontId| format!("F{}", font_ids.iter().position(|x| *x == id).unwrap_or(0) + 1);
    let mut w = Writer { buf: b"%PDF-1.7\n%\xe2\xe3\xcf\xd3\n".to_vec(), offsets: vec![0] };
    // object numbers: 1 catalog, 2 pages, 3 info, then fonts (5 objects each), then pages (2 each)
    let font_base = 4;
    let page_base = font_base + font_ids.len() * 5;
    let mut font_dict = String::new();
    for (k, id) in font_ids.iter().enumerate() {
        let n = font_base + k * 5;
        let f = fonts::get(*id);
        let glyphs = &used[id];
        font_dict.push_str(&format!("/{} {} 0 R ", res_name(*id), n));
        let base = format!("TAB{}+{}", (b'A' + k as u8 % 26) as char, f.name);
        w.obj(n, format!("<< /Type /Font /Subtype /Type0 /BaseFont /{} /Encoding /Identity-H /DescendantFonts [{} 0 R] /ToUnicode {} 0 R >>", base, n + 1, n + 4).as_bytes());
        let widths: String = glyphs.iter().map(|(g, _)| format!("{} [{}]", g, (f.advance(*g) as f32 * 1000.0 / f.upem).round())).collect::<Vec<_>>().join(" ");
        w.obj(
            n + 1,
            format!("<< /Type /Font /Subtype /CIDFontType2 /BaseFont /{} /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /FontDescriptor {} 0 R /W [{}] /CIDToGIDMap /Identity >>", base, n + 2, widths).as_bytes(),
        );
        let bb = f.face.global_bounding_box();
        let sc = 1000.0 / f.upem;
        w.obj(
            n + 2,
            format!(
                "<< /Type /FontDescriptor /FontName /{} /Flags {} /FontBBox [{} {} {} {}] /ItalicAngle {} /Ascent {} /Descent {} /CapHeight {} /StemV 80 /FontFile2 {} 0 R >>",
                base,
                if id.style & 2 != 0 { 96 } else { 32 },
                (bb.x_min as f32 * sc) as i32,
                (bb.y_min as f32 * sc) as i32,
                (bb.x_max as f32 * sc) as i32,
                (bb.y_max as f32 * sc) as i32,
                if id.style & 2 != 0 { -12 } else { 0 },
                (f.face.ascender() as f32 * sc) as i32,
                (f.face.descender() as f32 * sc) as i32,
                (f.face.capital_height().unwrap_or(f.face.ascender()) as f32 * sc) as i32,
                n + 3
            )
            .as_bytes(),
        );
        w.stream(n + 3, &format!("/Length1 {}", f.data.len()), f.data);
        let mut cmap = String::from("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n");
        let entries: Vec<String> = glyphs
            .iter()
            .map(|(g, ch)| {
                let mut u = [0u16; 2];
                let hex: String = ch.encode_utf16(&mut u).iter().map(|x| format!("{:04X}", x)).collect();
                format!("<{:04X}> <{}>", g, hex)
            })
            .collect();
        for chunk in entries.chunks(100) {
            cmap.push_str(&format!("{} beginbfchar\n{}\nendbfchar\n", chunk.len(), chunk.join("\n")));
        }
        cmap.push_str("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");
        w.stream(n + 4, "", cmap.as_bytes());
    }
    let mut kids = vec![];
    for (pi, p) in pages.iter().enumerate() {
        let n = page_base + pi * 2;
        kids.push(format!("{} 0 R", n));
        let mut c = String::new();
        for prim in &p.prims {
            match prim {
                Prim::Fill { x, y, w: ww, h, color } => {
                    c.push_str(&format!("{} rg {:.2} {:.2} {:.2} {:.2} re f\n", rgb(*color), x, p.h - y - h, ww, h));
                }
                Prim::Line { x1, y1, x2, y2, width, color } => {
                    c.push_str(&format!("{} RG {:.2} w {:.2} {:.2} m {:.2} {:.2} l S\n", rgb(*color), width, x1, p.h - y1, x2, p.h - y2));
                }
                Prim::Path { d, fill, stroke, width } => {
                    let ops = path_ops(d, p.h);
                    if ops.is_empty() {
                        continue;
                    }
                    if let Some(f) = fill {
                        c.push_str(&format!("{} rg\n", rgb(*f)));
                    }
                    if let Some(s) = stroke {
                        c.push_str(&format!("{} RG {:.2} w\n", rgb(*s), width));
                    }
                    c.push_str(&ops);
                    c.push_str(match (fill.is_some(), stroke.is_some()) {
                        (true, true) => "B\n",
                        (true, false) => "f\n",
                        (false, true) => "S\n",
                        _ => "n\n",
                    });
                }
                Prim::Text { x, y, text, font, size, color, underline, strike, clip, rotate } => {
                    if text.is_empty() {
                        continue;
                    }
                    let f = fonts::get(*font);
                    let hex: String = text.chars().map(|ch| format!("{:04X}", f.glyph(ch))).collect();
                    c.push_str("q\n");
                    if let Some((cx, cy, cw, ch)) = clip {
                        c.push_str(&format!("{:.2} {:.2} {:.2} {:.2} re W n\n", cx, p.h - cy - ch, cw, ch));
                    }
                    let (bx, by) = (*x, p.h - *y);
                    let (s, co) = (rotate.to_radians().sin(), rotate.to_radians().cos());
                    c.push_str(&format!("BT /{} {:.2} Tf {} rg {:.4} {:.4} {:.4} {:.4} {:.2} {:.2} Tm <{}> Tj ET\n", res_name(*font), size, rgb(*color), co, s, -s, co, bx, by, hex));
                    let tw = f.width(text, *size);
                    if *underline {
                        c.push_str(&format!("{} RG {:.2} w {:.2} {:.2} m {:.2} {:.2} l S\n", rgb(*color), size / 16.0, bx, by - size * 0.12, bx + tw, by - size * 0.12));
                    }
                    if *strike {
                        c.push_str(&format!("{} RG {:.2} w {:.2} {:.2} m {:.2} {:.2} l S\n", rgb(*color), size / 16.0, bx, by + size * 0.3, bx + tw, by + size * 0.3));
                    }
                    c.push_str("Q\n");
                }
            }
        }
        w.obj(n, format!("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {:.2} {:.2}] /Resources << /Font << {}>> >> /Contents {} 0 R >>", p.w, p.h, font_dict, n + 1).as_bytes());
        w.stream(n + 1, "", c.as_bytes());
    }
    w.obj(1, b"<< /Type /Catalog /Pages 2 0 R >>");
    w.obj(2, format!("<< /Type /Pages /Kids [{}] /Count {} >>", kids.join(" "), pages.len()).as_bytes());
    let title_hex: String = title.encode_utf16().map(|u| format!("{:04X}", u)).collect();
    w.obj(3, format!("<< /Title <FEFF{}> /Producer (Tabula) >>", title_hex).as_bytes());
    let xref = w.buf.len();
    let count = w.offsets.len();
    let mut tail = format!("xref\n0 {}\n0000000000 65535 f \n", count);
    for o in &w.offsets[1..] {
        tail.push_str(&format!("{:010} 00000 n \n", o));
    }
    tail.push_str(&format!("trailer\n<< /Size {} /Root 1 0 R /Info 3 0 R >>\nstartxref\n{}\n%%EOF\n", count, xref));
    w.buf.extend_from_slice(tail.as_bytes());
    w.buf
}
