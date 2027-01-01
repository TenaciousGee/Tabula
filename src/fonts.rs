//! The fonts Tabula ships, for measuring and embedding text when printing.

use std::sync::LazyLock;

macro_rules! font {
    ($f:literal) => {
        include_bytes!(concat!(env!("CARGO_MANIFEST_DIR"), "/assets/fonts/", $f)) as &'static [u8]
    };
}

/// Font families: regular, bold, italic, bold italic.
const FAMILIES: [(&str, [&[u8]; 4]); 8] = [
    ("Carlito", [font!("Carlito-Regular.ttf"), font!("Carlito-Bold.ttf"), font!("Carlito-Italic.ttf"), font!("Carlito-BoldItalic.ttf")]),
    ("Caladea", [font!("Caladea-Regular.ttf"), font!("Caladea-Bold.ttf"), font!("Caladea-Italic.ttf"), font!("Caladea-BoldItalic.ttf")]),
    ("Liberation Sans", [font!("LiberationSans-Regular.ttf"), font!("LiberationSans-Bold.ttf"), font!("LiberationSans-Italic.ttf"), font!("LiberationSans-BoldItalic.ttf")]),
    ("Liberation Serif", [font!("LiberationSerif-Regular.ttf"), font!("LiberationSerif-Bold.ttf"), font!("LiberationSerif-Italic.ttf"), font!("LiberationSerif-BoldItalic.ttf")]),
    ("Liberation Mono", [font!("LiberationMono-Regular.ttf"), font!("LiberationMono-Bold.ttf"), font!("LiberationMono-Italic.ttf"), font!("LiberationMono-BoldItalic.ttf")]),
    ("DejaVu Sans", [font!("DejaVuSans.ttf"), font!("DejaVuSans.ttf"), font!("DejaVuSans.ttf"), font!("DejaVuSans.ttf")]),
    ("Inter", [font!("Inter-Regular.ttf"), font!("Inter-Bold.ttf"), font!("Inter-Italic.ttf"), font!("Inter-BoldItalic.ttf")]),
    ("IBM Plex Sans", [font!("IBMPlexSans-Regular.ttf"), font!("IBMPlexSans-Bold.ttf"), font!("IBMPlexSans-Italic.ttf"), font!("IBMPlexSans-BoldItalic.ttf")]),
];

/// A specific font file: family index and style (0 regular, 1 bold, 2 italic, 3 bold italic).
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, PartialOrd, Ord)]
pub struct FontId {
    pub family: u8,
    pub style: u8,
}

pub struct Font {
    pub name: String,
    pub data: &'static [u8],
    pub face: ttf_parser::Face<'static>,
    pub upem: f32,
}

static FONTS: LazyLock<Vec<Vec<Font>>> = LazyLock::new(|| {
    FAMILIES
        .iter()
        .map(|(name, files)| {
            files
                .iter()
                .enumerate()
                .map(|(i, d)| {
                    let face = ttf_parser::Face::parse(d, 0).expect("embedded font");
                    let upem = face.units_per_em() as f32;
                    let style = ["", "-Bold", "-Italic", "-BoldItalic"][i];
                    Font { name: format!("{}{}", name.replace(' ', ""), style), data: d, face, upem }
                })
                .collect()
        })
        .collect()
});

/// Map an Office font name to the embedded font used for it (as on screen).
pub fn font_for(name: &str, bold: bool, italic: bool) -> FontId {
    let fam = match name.to_ascii_lowercase().as_str() {
        "cambria" | "georgia" | "book antiqua" | "garamond" | "palatino linotype" | "caladea" => 1,
        "arial" | "helvetica" | "arial narrow" | "liberation sans" => 2,
        "times new roman" | "times" | "liberation serif" => 3,
        "courier new" | "consolas" | "lucida console" | "courier" | "liberation mono" => 4,
        "verdana" | "tahoma" | "segoe ui" | "trebuchet ms" | "dejavu sans" => 5,
        "inter" => 6,
        "ibm plex sans" => 7,
        _ => 0,
    };
    FontId { family: fam, style: (bold as u8) | ((italic as u8) << 1) }
}

pub fn get(id: FontId) -> &'static Font {
    &FONTS[id.family as usize][id.style as usize]
}

impl Font {
    pub fn glyph(&self, ch: char) -> u16 {
        self.face.glyph_index(ch).map(|g| g.0).unwrap_or(0)
    }
    /// Advance width of a glyph in font units.
    pub fn advance(&self, g: u16) -> u16 {
        self.face.glyph_hor_advance(ttf_parser::GlyphId(g)).unwrap_or(0)
    }
    /// Width of text in points at `size` points.
    pub fn width(&self, s: &str, size: f32) -> f32 {
        s.chars().map(|c| self.advance(self.glyph(c)) as f32).sum::<f32>() * size / self.upem
    }
    pub fn ascent(&self, size: f32) -> f32 {
        self.face.ascender() as f32 * size / self.upem
    }
    pub fn descent(&self, size: f32) -> f32 {
        -(self.face.descender() as f32) * size / self.upem
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn every_listed_family_is_its_own() {
        for (name, fam) in [("Carlito", 0), ("Inter", 6), ("IBM Plex Sans", 7)] {
            for (b, i) in [(false, false), (true, false), (false, true), (true, true)] {
                let id = super::font_for(name, b, i);
                assert_eq!(id.family, fam);
                assert!(super::get(id).width("Tabula 123", 11.0) > 30.0);
            }
        }
    }
}
