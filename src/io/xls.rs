//! Legacy Excel 97-2003 (.xls, BIFF8): values and formulas read via calamine, formatting by
//! `xls_read`; written natively (OLE2 compound file). Formulas the old format can't hold (those
//! with XLOOKUP, IFERROR and the like) are written as their calculated values.

use super::xls_formula::{Encoder, error_code};
use crate::value::Value;
use crate::workbook::*;
use std::collections::HashMap;
use std::io::Write;
use std::path::Path;

pub fn read(path: &Path) -> Result<Workbook, String> {
    let mut wb = super::ods::read_calamine(path, without_charts(path))?;
    if super::xls_read::formatting(path, &mut wb).is_none() {
        // Excel 5.0/95 and earlier
        wb.lost.push("formatting (the file is from before Excel 97)".into());
    }
    Ok(wb)
}

/// The file with its charts' records put aside, if it has any, so that the reader of values doesn't
/// take the figures in them for cells.
fn without_charts(path: &Path) -> Option<Vec<u8>> {
    let mut c = cfb::CompoundFile::open(std::io::Cursor::new(std::fs::read(path).ok()?)).ok()?;
    let name = ["/Workbook", "/Book"].into_iter().find(|n| c.is_stream(n))?;
    let mut s = vec![];
    std::io::Read::read_to_end(&mut c.open_stream(name).ok()?, &mut s).ok()?;
    if !super::xls_charts::hide(&mut s) {
        return None;
    }
    c.open_stream(name).ok()?.write_all(&s).ok()?;
    c.flush().ok()?;
    Some(c.into_inner().into_inner())
}

pub(super) struct Buf(pub(super) Vec<u8>);
impl Buf {
    pub(super) fn rec(&mut self, id: u16, data: &[u8]) {
        let mut d = data;
        let mut first = true;
        loop {
            let n = d.len().min(8224);
            self.0.extend_from_slice(&(if first { id } else { 0x003C }).to_le_bytes());
            self.0.extend_from_slice(&(n as u16).to_le_bytes());
            self.0.extend_from_slice(&d[..n]);
            d = &d[n..];
            first = false;
            if d.is_empty() {
                break;
            }
        }
    }
}

/// Every different text once, numbered, in records that go on where the last one filled up.
#[derive(Default)]
struct Texts {
    index: HashMap<String, u32>,
    list: Vec<Vec<u16>>,
    uses: u32,
}

impl Texts {
    fn add(&mut self, t: &str) -> u32 {
        self.uses += 1;
        if let Some(i) = self.index.get(t) {
            return *i;
        }
        let i = self.list.len() as u32;
        self.index.insert(t.to_string(), i);
        self.list.push(t.encode_utf16().take(32767).collect());
        i
    }

    fn write(&self, out: &mut Buf) {
        const FULL: usize = 8224;
        let mut parts: Vec<Vec<u8>> = vec![[self.uses.to_le_bytes(), (self.list.len() as u32).to_le_bytes()].concat()];
        for t in &self.list {
            let wide = t.iter().any(|c| *c > 255);
            let size = if wide { 2 } else { 1 };
            if parts.last().unwrap().len() + 3 + size > FULL {
                parts.push(vec![]);
            }
            let p = parts.last_mut().unwrap();
            p.extend((t.len() as u16).to_le_bytes());
            p.push(wide as u8);
            for c in t {
                if parts.last().unwrap().len() + size > FULL {
                    // text that goes on in the next record says again how it's kept
                    parts.push(vec![wide as u8]);
                }
                let p = parts.last_mut().unwrap();
                if wide { p.extend(c.to_le_bytes()) } else { p.push(*c as u8) }
            }
        }
        for (i, p) in parts.iter().enumerate() {
            out.rec(if i == 0 { 0x00FC } else { 0x003C }, p);
        }
    }
}

pub(super) fn u16b(v: u16) -> [u8; 2] {
    v.to_le_bytes()
}

pub(super) fn xl_string16(s: &str, max: usize) -> Vec<u8> {
    let u: Vec<u16> = s.encode_utf16().take(max).collect();
    let mut v = Vec::with_capacity(3 + u.len() * 2);
    v.extend_from_slice(&(u.len() as u16).to_le_bytes());
    v.push(1); // UTF-16LE
    for c in u {
        v.extend_from_slice(&c.to_le_bytes());
    }
    v
}

fn xl_string8(s: &str) -> Vec<u8> {
    let u: Vec<u16> = s.encode_utf16().take(255).collect();
    let mut v = vec![u.len() as u8, 1];
    for c in u {
        v.extend_from_slice(&c.to_le_bytes());
    }
    v
}

pub(super) fn bof(dt: u16) -> Vec<u8> {
    let mut v = Vec::new();
    v.extend_from_slice(&u16b(0x0600));
    v.extend_from_slice(&u16b(dt));
    v.extend_from_slice(&u16b(0x0DBB));
    v.extend_from_slice(&u16b(0x07CC));
    v.extend_from_slice(&0u32.to_le_bytes());
    v.extend_from_slice(&6u32.to_le_bytes());
    v
}

pub(super) struct Palette {
    colors: Vec<u32>,
}
impl Palette {
    pub(super) fn idx(&mut self, rgb: u32) -> u16 {
        if let Some(p) = self.colors.iter().position(|c| *c == rgb) {
            return 8 + p as u16;
        }
        if self.colors.len() < 56 {
            self.colors.push(rgb);
            return 8 + self.colors.len() as u16 - 1;
        }
        // nearest
        let d = |a: u32, b: u32| {
            let f = |s: u32| ((a >> s) & 255) as i32 - ((b >> s) & 255) as i32;
            f(16).pow(2) + f(8).pow(2) + f(0).pow(2)
        };
        8 + self.colors.iter().enumerate().min_by_key(|(_, c)| d(**c, rgb)).map(|(i, _)| i).unwrap_or(0) as u16
    }
}

fn border_code(b: &Border) -> u32 {
    match b.style {
        BorderStyle::None => 0,
        BorderStyle::Thin => 1,
        BorderStyle::Medium => 2,
        BorderStyle::Dashed => 3,
        BorderStyle::Dotted => 4,
        BorderStyle::Thick => 5,
        BorderStyle::Double => 6,
        BorderStyle::Hair => 7,
        BorderStyle::MediumDashed => 8,
        BorderStyle::DashDot => 9,
        BorderStyle::MediumDashDot => 10,
        BorderStyle::DashDotDot => 11,
        BorderStyle::MediumDashDotDot => 12,
        BorderStyle::SlantDashDot => 13,
    }
}

pub fn write(wb: &Workbook, path: &Path) -> Result<Vec<String>, String> {
    let mut pal = Palette { colors: vec![0x000000, 0xFFFFFF] };
    // fonts and formats
    let mut font_keys: Vec<super::xls_charts::FontKey> = Vec::new();
    let mut fmt_codes: Vec<String> = Vec::new();
    let mut xf_for_style: HashMap<u32, u16> = HashMap::new();
    let mut xfs: Vec<Vec<u8>> = Vec::new();
    let mut used: Vec<u32> = wb.sheets.iter().flat_map(|s| s.cells.values().map(|c| c.style).chain(s.col_styles.values().copied()).chain(s.row_styles.values().copied())).collect();
    used.push(0);
    used.sort();
    used.dedup();
    // (style 0 comes first: it's the standard format, number 15)
    for sid in used {
        let st = wb.style(sid);
        let fk = (st.font_name.clone(), st.font_size, st.bold, st.italic, st.underline, st.strike, st.script, st.font_color);
        let fi = match font_keys.iter().position(|k| *k == fk) {
            Some(i) => i,
            None => {
                font_keys.push(fk);
                font_keys.len() - 1
            }
        };
        // font index 4 does not exist in BIFF; we write 5 defaults first
        let ifnt = (fi + 5 + 1) as u16;
        let ifmt: u16 = if st.num_fmt.eq_ignore_ascii_case("general") {
            0
        } else if st.num_fmt == super::xlsx::short_date() && !st.fixed_date {
            // follows the region of whoever opens it
            14
        } else {
            match fmt_codes.iter().position(|f| *f == st.num_fmt) {
                Some(i) => 164 + i as u16,
                None => {
                    fmt_codes.push(st.num_fmt.clone());
                    164 + fmt_codes.len() as u16 - 1
                }
            }
        };
        let mut x = Vec::with_capacity(20);
        x.extend_from_slice(&u16b(ifnt));
        x.extend_from_slice(&u16b(ifmt));
        let prot = (st.locked as u16) | ((st.hidden as u16) << 1);
        x.extend_from_slice(&u16b(prot)); // parent 0, cell XF
        let alc: u8 = match st.h_align {
            HAlign::General => 0,
            HAlign::Left => 1,
            HAlign::Center => 2,
            HAlign::Right => 3,
            HAlign::Fill => 4,
            HAlign::Justify => 5,
            HAlign::CenterAcross => 6,
        };
        let valc: u8 = match st.v_align {
            VAlign::Top => 0,
            VAlign::Center => 1,
            VAlign::Bottom => 2,
        };
        x.push(alc | ((st.wrap as u8) << 3) | (valc << 4));
        let trot = if st.rotation == 270 { 255 } else if st.rotation >= 0 { st.rotation.min(90) as u8 } else { (90 + (-st.rotation).min(90)) as u8 };
        x.push(trot);
        x.push(st.indent.min(15) | ((st.shrink as u8) << 4));
        x.push(0xFC);
        let mut bcol = |b: &Border| if b.style == BorderStyle::None { 0u32 } else { pal.idx(b.color) as u32 };
        let (cl, cr, ct, cb) = (bcol(&st.left), bcol(&st.right), bcol(&st.top), bcol(&st.bottom));
        let b1: u32 = border_code(&st.left) | (border_code(&st.right) << 4) | (border_code(&st.top) << 8) | (border_code(&st.bottom) << 12) | (cl << 16) | (cr << 23);
        x.extend_from_slice(&b1.to_le_bytes());
        let fls: u32 = if st.fill.is_some() { 1 } else { 0 };
        let b2: u32 = ct | (cb << 7) | (fls << 26);
        x.extend_from_slice(&b2.to_le_bytes());
        let fore = st.fill.map(|c| pal.idx(c)).unwrap_or(64);
        let back: u16 = 65;
        x.extend_from_slice(&u16b(fore | (back << 7)));
        xf_for_style.insert(sid, 15 + xfs.len() as u16);
        xfs.push(x);
    }

    // conditional formats, as they may need colours too
    let sheet_no = |n: &str| wb.sheet_index(n).and_then(|i| u16::try_from(i).ok());
    let rules: Vec<Vec<u8>> = wb.sheets.iter().map(|sh| cond_formats(sh, &mut pal)).collect();
    for c in wb.sheets.iter().filter_map(|s| s.tab_color) {
        pal.idx(c);
    }
    // charts, which add their own fonts, formats and colours
    let default_font = font_keys[0].0.clone();
    let mut format = |code: &str| -> u16 {
        if code.eq_ignore_ascii_case("general") {
            return 0;
        }
        164 + fmt_codes.iter().position(|f| f == code).unwrap_or_else(|| {
            fmt_codes.push(code.to_string());
            fmt_codes.len() - 1
        }) as u16
    };
    let mut look = super::xls_charts::Shared { colours: &mut pal, fonts: &mut font_keys, format: &mut format };
    let alone: Vec<bool> = wb.sheets.iter().map(|s| super::xls_charts::is_chart_sheet(wb, s)).collect();
    let charts: Vec<Vec<Vec<u8>>> = wb.sheets.iter().zip(&alone).map(|(s, own)| super::xls_charts::kept(wb, s).map(|c| super::xls_charts::stream(wb, c, &mut look, &default_font, Some(s).filter(|_| *own))).collect()).collect();
    let mut texts = Texts::default();

    // ---- globals ----
    let mut g = Buf(Vec::new());
    g.rec(0x0809, &bof(0x0005));
    let cipher = wb.password.as_ref().map(|p| crate::crypt::XlsLock::new(p));
    if let Some(l) = &cipher {
        g.rec(0x002F, &l.record); // FILEPASS
    }
    g.rec(0x00E1, &[0xB0, 0x04]); // INTERFACEHDR (codepage 1200)
    g.rec(0x00C1, &[0, 0]); // MMS
    g.rec(0x00E2, &[]); // INTERFACEEND
    let mut wa = xl_string16("Tabula", 100);
    wa.resize(112, b' ');
    g.rec(0x005C, &wa); // WRITEACCESS
    g.rec(0x0042, &u16b(1200)); // CODEPAGE
    g.rec(0x0161, &u16b(0)); // DSF
    g.rec(0x013D, &(0..wb.sheets.len() as u16).flat_map(|i| i.to_le_bytes()).collect::<Vec<u8>>()); // TABID
    let lock = wb.protection.clone().unwrap_or_default();
    g.rec(0x0019, &u16b(lock.windows as u16)); // WINDOWPROTECT
    g.rec(0x0012, &u16b(lock.structure as u16)); // PROTECT
    g.rec(0x0013, &u16b(lock.key.old.unwrap_or(0))); // PASSWORD
    g.rec(0x01AF, &u16b(0)); // PROT4REV
    g.rec(0x01BC, &u16b(0)); // PROT4REVPASS
    let mut w1 = Vec::new();
    for v in [0x0168u16, 0x001E, 0x4C80, 0x2A30, 0x0038, wb.active as u16, 0, 1, 0x0258] {
        w1.extend_from_slice(&v.to_le_bytes());
    }
    g.rec(0x003D, &w1); // WINDOW1
    g.rec(0x0040, &u16b(0)); // BACKUP
    g.rec(0x008D, &u16b(0)); // HIDEOBJ
    g.rec(0x0022, &u16b(0)); // DATEMODE 1900
    g.rec(0x000E, &u16b(1)); // PRECISION
    g.rec(0x01B7, &u16b(0)); // REFRESHALL
    g.rec(0x00DA, &u16b(0)); // BOOKBOOL
    let font_rec = |name: &str, size: u16, bold: bool, italic: bool, ul: Underline, strike: bool, script: u8, icv: u16| -> Vec<u8> {
        let mut f = Vec::new();
        f.extend_from_slice(&u16b(size * 2)); // tenths of point -> twips
        f.extend_from_slice(&u16b((bold as u16) | ((italic as u16) << 1) | ((strike as u16) << 3)));
        f.extend_from_slice(&u16b(icv));
        f.extend_from_slice(&u16b(if bold { 700 } else { 400 }));
        f.extend_from_slice(&u16b(script as u16));
        f.push(match ul {
            Underline::None => 0,
            Underline::Single => 1,
            Underline::Double => 2,
            Underline::SingleAccounting => 0x21,
            Underline::DoubleAccounting => 0x22,
        });
        f.push(2);
        f.push(0);
        f.push(0);
        f.extend_from_slice(&xl_string8(name));
        f
    };
    for _ in 0..5 {
        let k = &font_keys[0];
        g.rec(0x0031, &font_rec(&k.0, k.1, k.2, k.3, k.4, k.5, k.6, k.7.map(|c| pal.idx(c)).unwrap_or(0x7FFF)));
    }
    for k in &font_keys {
        let icv = k.7.map(|c| pal.idx(c)).unwrap_or(0x7FFF);
        g.rec(0x0031, &font_rec(&k.0, k.1, k.2, k.3, k.4, k.5, k.6, icv));
    }
    for (i, code) in fmt_codes.iter().enumerate() {
        let mut d = u16b(164 + i as u16).to_vec();
        d.extend_from_slice(&xl_string16(code, 255));
        g.rec(0x041E, &d);
    }
    // 15 style XFs, then the cells' own, the standard one first
    for i in 0..15 {
        let mut x = vec![0u8; 20];
        x[4..6].copy_from_slice(&u16b(0xFFF5));
        x[9] = if i == 0 { 0 } else { 0xF4 };
        if i == 0 {
            // the Normal style looks like the standard cell
            x.copy_from_slice(&xfs[0]);
            x[4..6].copy_from_slice(&u16b(0xFFF5));
            g.rec(0x00E0, &x);
            continue;
        }
        x[6] = 0x20; // bottom aligned
        x[18..20].copy_from_slice(&u16b(64 | (65 << 7)));
        g.rec(0x00E0, &x);
    }
    for x in &xfs {
        g.rec(0x00E0, x);
    }
    g.rec(0x0293, &[0x00, 0x80, 0x00, 0xFF]); // STYLE Normal
    // PALETTE
    let mut p = u16b(56).to_vec();
    for i in 0..56 {
        let c = pal.colors.get(i).copied().unwrap_or(0xFFFFFF);
        p.extend_from_slice(&[(c >> 16) as u8, (c >> 8) as u8, c as u8, 0]);
    }
    g.rec(0x0092, &p);
    g.rec(0x0160, &u16b(0)); // USESELFS
    // BOUNDSHEET placeholders
    let mut bs_pos = Vec::new();
    for (sh, chart) in wb.sheets.iter().zip(&alone) {
        bs_pos.push(g.0.len() + 4);
        let mut d = vec![0u8; 6];
        d[4] = if sh.hidden { 1 } else { 0 };
        d[5] = if *chart { 2 } else { 0 };
        d.extend_from_slice(&xl_string8(&sh.name));
        g.rec(0x0085, &d);
    }
    g.rec(0x008C, &[0x2C, 0x01, 0x2C, 0x01]); // COUNTRY UK
    // references to other sheets, names, print areas
    let n = wb.sheets.len() as u16;
    g.rec(0x01AE, &[u16b(n), u16b(0x0401)].concat()); // SUPBOOK (this workbook)
    let mut ext = u16b(n).to_vec();
    for i in 0..n {
        ext.extend([u16b(0), u16b(i), u16b(i)].concat());
    }
    g.rec(0x0017, &ext); // EXTERNSHEET
    let name_table = super::xls_formula::name_table(wb);
    for t in &name_table {
        let d = &crate::names::list(wb, t.sheet)[t.at];
        let u: Vec<u16> = d.name.encode_utf16().take(255).collect();
        let mut r = [u16b(d.hidden as u16), [0, u.len() as u8], u16b(t.tokens.len() as u16), u16b(0), u16b(t.sheet.map_or(0, |i| i as u16 + 1)), [0; 2], [0; 2]].concat();
        r.push(1);
        r.extend(u.iter().flat_map(|c| c.to_le_bytes()));
        r.extend(&t.tokens);
        g.rec(0x0018, &r); // LBL
    }
    for (i, sh) in wb.sheets.iter().enumerate() {
        if let Some(a) = sh.print_area {
            let mut d = [u16b(0x20), [0, 1], u16b(11), u16b(0), u16b(i as u16 + 1), [0; 2], [0; 2], [0, 6]].concat();
            d.push(0x3B);
            for v in [i as u32, a.r1.min(65535), a.r2.min(65535), a.c1.min(255), a.c2.min(255)] {
                d.extend(u16b(v as u16));
            }
            g.rec(0x0018, &d);
        }
        if let Some(a) = sh.autofilter.as_ref().map(|a| a.range).filter(|r| super::xls_filters::range_fits(*r)) {
            let mut d = [u16b(0x21), [0, 1], u16b(11), u16b(0), u16b(i as u16 + 1), [0; 2], [0; 2], [0, 0x0D]].concat();
            d.push(0x3B);
            for v in [i as u32, a.r1, a.r2, a.c1, a.c2] {
                d.extend(u16b(v as u16));
            }
            g.rec(0x0018, &d);
        }
        // rows and columns to repeat on every page
        if let Some(t) = sh.names.iter().find(|d| d.name == "_xlnm.Print_Titles") {
            let mut areas = vec![];
            crate::formula::parser::rewrite_refs(&t.refers, |r| {
                let g = r.range();
                if !r.invalid && r.sheet.as_deref().is_some_and(|s| s.eq_ignore_ascii_case(&sh.name)) && (r.kind == crate::formula::parser::RefKind::Cols || g.r2 < 65536) && (r.kind == crate::formula::parser::RefKind::Rows || g.c2 < 256) {
                    areas.push(g);
                }
                r.clone()
            });
            areas.truncate(2);
            let mut t = vec![];
            for a in &areas {
                t.push(0x3B);
                for v in [i as u32, a.r1.min(65535), a.r2.min(65535), a.c1.min(255), a.c2.min(255)] {
                    t.extend(u16b(v as u16));
                }
            }
            if areas.len() == 2 {
                t.push(0x10);
                t.splice(0..0, [vec![0x29], u16b(t.len() as u16).to_vec()].concat());
            }
            if !t.is_empty() {
                let mut d = [u16b(0x20), [0, 1], u16b(t.len() as u16), u16b(0), u16b(i as u16 + 1), [0; 2], [0; 2], [0, 7]].concat();
                d.extend(t);
                g.rec(0x0018, &d);
            }
        }
    }

    // ---- sheets ----
    let mut out: Vec<u8> = Vec::new();
    let mut sheet_at = vec![];
    for (si, sh) in wb.sheets.iter().enumerate() {
        let off = out.len() as u32;
        sheet_at.push(off);
        if alone[si] {
            out.extend(&charts[si][0]);
            continue;
        }
        let mut s = Buf(Vec::new());
        s.rec(0x0809, &bof(0x0010));
        let (rows, cols) = sh.used_extent();
        let rows = rows.min(65536);
        let cols = cols.min(256);
        s.rec(0x000D, &u16b(1)); // CALCMODE auto
        s.rec(0x000C, &u16b(100)); // CALCCOUNT
        s.rec(0x000F, &u16b(1)); // REFMODE A1
        s.rec(0x0011, &u16b(0)); // ITERATION
        s.rec(0x0010, &0.001f64.to_le_bytes()); // DELTA
        s.rec(0x005F, &u16b(1)); // SAVERECALC
        s.rec(0x002A, &u16b(sh.page.headings as u16)); // PRINTHEADERS
        s.rec(0x002B, &u16b(sh.page.gridlines as u16)); // PRINTGRIDLINES
        s.rec(0x0082, &u16b(1)); // GRIDSET
        let max_lvl_r = sh.row_outline.values().copied().max().unwrap_or(0);
        let max_lvl_c = sh.col_outline.values().copied().max().unwrap_or(0);
        let mut guts = Vec::new();
        for v in [0u16, 0, if max_lvl_r > 0 { max_lvl_r as u16 + 1 } else { 0 }, if max_lvl_c > 0 { max_lvl_c as u16 + 1 } else { 0 }] {
            guts.extend_from_slice(&v.to_le_bytes());
        }
        s.rec(0x0080, &guts); // GUTS
        let dh = sh.def_row_height.unwrap_or(DEFAULT_ROW_HEIGHT);
        s.rec(0x0225, &[u16b(sh.def_row_height.is_some() as u16), u16b((dh * 15.0) as u16)].concat()); // DEFAULTROWHEIGHT
        s.rec(0x0081, &u16b(0x04C1 | if sh.page.fit != FitMode::None { 0x100 } else { 0 })); // WSBOOL
        page_setup(&mut s, &sh.page);
        for (id, v) in crate::protect::sheet_to_xls(sh).0 {
            s.rec(id, &u16b(v)); // PROTECT, SCENPROTECT, OBJECTPROTECT, PASSWORD
        }
        s.rec(0x0055, &u16b(8)); // DEFCOLWIDTH
        // COLINFO
        let mut colset: Vec<u32> = sh.col_widths.keys().chain(sh.hidden_cols.iter()).chain(sh.col_outline.keys()).chain(sh.col_styles.keys()).chain(sh.collapsed_cols.iter()).copied().filter(|c| *c < 256).collect();
        colset.sort();
        colset.dedup();
        for c in colset {
            let w = sh.col_widths.get(&c).or(sh.def_col_width.as_ref()).copied().unwrap_or(DEFAULT_COL_WIDTH);
            let mut d = Vec::new();
            d.extend_from_slice(&u16b(c as u16));
            d.extend_from_slice(&u16b(c as u16));
            d.extend_from_slice(&u16b((w * 256.0 / 7.0).round().min(65280.0) as u16));
            d.extend_from_slice(&u16b(sh.col_styles.get(&c).and_then(|s| xf_for_style.get(s)).copied().unwrap_or(15)));
            let lvl = *sh.col_outline.get(&c).unwrap_or(&0) as u16;
            d.extend_from_slice(&u16b((sh.hidden_cols.contains(&c) as u16) | (lvl.min(7) << 8) | ((sh.collapsed_cols.contains(&c) as u16) << 12)));
            d.extend_from_slice(&u16b(0));
            s.rec(0x007D, &d);
        }
        // DIMENSIONS
        let mut dim = Vec::new();
        dim.extend_from_slice(&0u32.to_le_bytes());
        dim.extend_from_slice(&rows.to_le_bytes());
        dim.extend_from_slice(&u16b(0));
        dim.extend_from_slice(&u16b(cols as u16));
        dim.extend_from_slice(&u16b(0));
        for (id, d) in super::xls_filters::records(wb, si) {
            s.rec(id, &d);
        }
        s.rec(0x0200, &dim);
        // ROW records for custom rows
        let mut rowset: Vec<u32> = sh.row_heights.keys().chain(sh.hidden_rows.iter()).chain(sh.filtered_rows.iter()).chain(sh.row_outline.keys()).chain(sh.row_styles.keys()).chain(sh.collapsed_rows.iter()).copied().filter(|r| *r < 65536).collect();
        rowset.sort();
        rowset.dedup();
        for r in rowset {
            let h = sh.row_heights.get(&r).copied();
            let mut d = Vec::new();
            d.extend_from_slice(&u16b(r as u16));
            d.extend_from_slice(&u16b(0));
            d.extend_from_slice(&u16b(cols.max(1) as u16));
            let twips = h.map(|px| (px * 15.0) as u16).unwrap_or((dh * 15.0) as u16 | 0x8000);
            let xf = sh.row_styles.get(&r).and_then(|s| xf_for_style.get(s)).copied();
            d.extend_from_slice(&u16b(twips));
            d.extend_from_slice(&u16b(0));
            d.extend_from_slice(&u16b(0));
            let lvl = *sh.row_outline.get(&r).unwrap_or(&0) as u16;
            let hidden = sh.hidden_rows.contains(&r) || sh.filtered_rows.contains(&r);
            let grbit = lvl.min(7) | ((hidden as u16) << 5) | ((h.is_some() as u16) << 6) | ((sh.collapsed_rows.contains(&r) as u16) << 4) | ((xf.is_some() as u16) << 7) | 0x0100;
            d.extend_from_slice(&u16b(grbit));
            d.extend_from_slice(&u16b(xf.unwrap_or(15)));
            s.rec(0x0208, &d);
        }
        let find_name = |raw: &str| super::xls_formula::name_number(wb, si, raw, |f| name_table.iter().position(|t| (t.sheet, t.at) == f));
        let enc = Encoder { sheet: &sheet_no, base: None, name: &find_name };
        for ((r, c), cell) in sh.cells.iter() {
            if *r >= 65536 || *c >= 256 {
                continue;
            }
            let ixfe = *xf_for_style.get(&sh.style_id(*r, *c)).unwrap_or(&15);
            let mut head = [u16b(*r as u16), u16b(*c as u16), u16b(ixfe)].concat();
            if let Some(t) = crate::tables::plain_ast(wb, si, *r, *c, cell).and_then(|e| enc.encode(&e)) {
                let mut string = None;
                match &cell.value {
                    Value::Number(n) => head.extend(n.to_le_bytes()),
                    Value::Bool(b) => head.extend([1, 0, *b as u8, 0, 0, 0, 0xFF, 0xFF]),
                    Value::Error(e) => head.extend([2, 0, error_code(e), 0, 0, 0, 0xFF, 0xFF]),
                    Value::Text(t) if !t.is_empty() => {
                        head.extend([0, 0, 0, 0, 0, 0, 0xFF, 0xFF]);
                        string = Some(xl_string16(t, 4000));
                    }
                    _ => head.extend([3, 0, 0, 0, 0, 0, 0xFF, 0xFF]),
                }
                head.extend([0; 6]);
                head.extend(u16b(t.len() as u16));
                head.extend(t);
                s.rec(0x0006, &head);
                if let Some(t) = string {
                    s.rec(0x0207, &t);
                }
                continue;
            }
            match &cell.value {
                Value::Number(n) => {
                    head.extend_from_slice(&n.to_le_bytes());
                    s.rec(0x0203, &head);
                }
                Value::Text(t) => {
                    head.extend(texts.add(t).to_le_bytes());
                    s.rec(0x00FD, &head);
                }
                Value::Bool(b) => {
                    head.extend_from_slice(&[*b as u8, 0]);
                    s.rec(0x0205, &head);
                }
                Value::Error(e) => {
                    head.extend_from_slice(&[error_code(e), 1]);
                    s.rec(0x0205, &head);
                }
                Value::Empty => {
                    if cell.style != 0 {
                        s.rec(0x0201, &head);
                    }
                }
            }
        }
        // results that spill over cells of their own
        for ((r, c), v) in &sh.spill {
            if *r >= 65536 || *c >= 256 || sh.spill_src.contains_key(&(*r, *c)) || sh.get(*r, *c).is_some_and(|x| !x.value.is_empty()) {
                continue;
            }
            let ixfe = *xf_for_style.get(&sh.style_id(*r, *c)).unwrap_or(&15);
            let mut head = [u16b(*r as u16), u16b(*c as u16), u16b(ixfe)].concat();
            match v {
                Value::Number(n) => {
                    head.extend(n.to_le_bytes());
                    s.rec(0x0203, &head);
                }
                Value::Text(t) => {
                    head.extend(texts.add(t).to_le_bytes());
                    s.rec(0x00FD, &head);
                }
                _ => {}
            }
        }
        super::xls_notes::write(&mut s, wb, si, &charts[si]);
        // WINDOW2
        let frozen = sh.freeze_rows > 0 || sh.freeze_cols > 0;
        let mut grbit: u16 = 0x0002 | 0x0004 | 0x0010 | 0x0020 | 0x0080;
        if !sh.show_gridlines {
            grbit &= !0x0002;
        }
        if si == wb.active {
            grbit |= 0x0200 | 0x0400;
        }
        if frozen {
            grbit |= 0x0008 | 0x0100;
        }
        let mut w2 = Vec::new();
        w2.extend_from_slice(&u16b(grbit));
        w2.extend_from_slice(&u16b(0));
        w2.extend_from_slice(&u16b(0));
        w2.extend_from_slice(&u16b(64));
        w2.extend_from_slice(&u16b(0));
        w2.extend_from_slice(&u16b(0));
        w2.extend_from_slice(&u16b(0));
        w2.extend_from_slice(&0u32.to_le_bytes());
        s.rec(0x023E, &w2);
        let z = (sh.zoom * 100.0).round() as u16;
        if z != 100 {
            s.rec(0x00A0, &[u16b(z), u16b(100)].concat()); // SCL
        }
        if frozen {
            let mut pn = Vec::new();
            pn.extend_from_slice(&u16b(sh.freeze_cols.min(255) as u16));
            pn.extend_from_slice(&u16b(sh.freeze_rows.min(65535) as u16));
            pn.extend_from_slice(&u16b(sh.freeze_rows.min(65535) as u16));
            pn.extend_from_slice(&u16b(sh.freeze_cols.min(255) as u16));
            let act: u8 = match (sh.freeze_rows > 0, sh.freeze_cols > 0) {
                (true, true) => 0,
                (true, false) => 2,
                _ => 1,
            };
            pn.push(act);
            pn.push(0);
            s.rec(0x0041, &pn);
        }
        let (cr, cc) = (sh.cursor.0.min(65535) as u16, sh.cursor.1.min(255) as u16);
        let pane = match (frozen, sh.freeze_rows > 0, sh.freeze_cols > 0) {
            (false, ..) => 3u8,
            (_, true, true) => 0,
            (_, true, false) => 2,
            _ => 1,
        };
        s.rec(0x001D, &[vec![pane], u16b(cr).into(), u16b(cc).into(), u16b(0).into(), u16b(1).into(), u16b(cr).into(), u16b(cr).into(), vec![cc as u8, cc as u8]].concat()); // SELECTION
        if let Some(w) = sh.def_col_width {
            s.rec(0x0099, &u16b((w * 256.0 / 7.0).round() as u16)); // STANDARDWIDTH
        }
        let merges: Vec<_> = sh.merges.iter().filter(|m| m.r2 < 65536 && m.c2 < 256).collect();
        for chunk in merges.chunks(1000) {
            let mut d = u16b(chunk.len() as u16).to_vec();
            for m in chunk {
                d.extend_from_slice(&u16b(m.r1 as u16));
                d.extend_from_slice(&u16b(m.r2 as u16));
                d.extend_from_slice(&u16b(m.c1 as u16));
                d.extend_from_slice(&u16b(m.c2 as u16));
            }
            s.rec(0x00E5, &d);
        }
        s.0.extend_from_slice(&rules[si]);
        for (id, d) in sh.links.iter().filter_map(crate::weblinks::to_xls).flatten() {
            s.rec(id, &d); // HLINK, HLINKTOOLTIP
        }
        let dv = super::rules::xls_records(wb, si, &name_table).0;
        if !dv.is_empty() {
            let mut d = vec![0u8; 10];
            d.extend(u32::MAX.to_le_bytes());
            d.extend((dv.len() as u32).to_le_bytes());
            s.rec(0x01B2, &d); // DVAL
            for d in &dv {
                s.rec(0x01BE, d); // DV
            }
        }
        if let Some(c) = sh.tab_color {
            let mut d = vec![0u8; 12];
            d[0..2].copy_from_slice(&u16b(0x0862));
            d.extend(20u32.to_le_bytes());
            d.extend((pal.idx(c) as u32).to_le_bytes());
            s.rec(0x0862, &d); // SHEETEXT
        }
        if let Some(d) = crate::protect::sheet_to_xls(sh).1 {
            s.rec(0x0867, &d); // FEATHEADR
        }
        s.rec(0x000A, &[]);
        out.extend_from_slice(&s.0);
    }
    super::xls_notes::write_group(&mut g, wb);
    texts.write(&mut g);
    g.rec(0x000A, &[]);
    for (i, at) in sheet_at.iter().enumerate() {
        let at = at + g.0.len() as u32;
        g.0[bs_pos[i]..bs_pos[i] + 4].copy_from_slice(&at.to_le_bytes());
    }
    g.0.extend_from_slice(&out);
    let mut out = g.0;
    if let Some(l) = &cipher {
        l.encrypt(&mut out);
    }
    if out.len() < 4096 {
        out.resize(4096, 0);
    }
    let file = std::fs::File::create(path).map_err(|e| e.to_string())?;
    let mut comp = cfb::CompoundFile::create_with_version(cfb::Version::V3, file).map_err(|e| e.to_string())?;
    {
        let mut st = comp.create_stream("/Workbook").map_err(|e| e.to_string())?;
        st.write_all(&out).map_err(|e| e.to_string())?;
    }
    comp.flush().map_err(|e| e.to_string())?;
    Ok(super::losses(wb, "xls"))
}

/// Page breaks, footer, margins and paper.
fn page_setup(s: &mut Buf, p: &PageSetup) {
    for (id, b, last) in [(0x001B, &p.row_breaks, 255u16), (0x001A, &p.col_breaks, 65535)] {
        if !b.is_empty() {
            let mut d = u16b(b.len() as u16).to_vec();
            for v in b.iter().take(1026) {
                d.extend([u16b(*v as u16), u16b(0), u16b(last)].concat());
            }
            s.rec(id, &d);
        }
    }
    s.rec(0x0014, &[]); // HEADER
    if p.page_numbers { s.rec(0x0015, &xl_string16("&CPage &P", 255)) } else { s.rec(0x0015, &[]) } // FOOTER
    s.rec(0x0083, &u16b(p.center_h as u16)); // HCENTER
    s.rec(0x0084, &u16b(0)); // VCENTER
    for (id, m) in [(0x0026, p.margins[2]), (0x0027, p.margins[3]), (0x0028, p.margins[0]), (0x0029, p.margins[1])] {
        // (through its digits, so that 0.7 stays 0.7)
        s.rec(id, &m.to_string().parse::<f64>().unwrap_or(0.7).to_le_bytes());
    }
    let (w, h) = match p.fit {
        FitMode::AllColumns => (1, 0),
        FitMode::AllRows => (0, 1),
        _ => (1, 1),
    };
    let mut d: Vec<u8> = [p.paper.excel_code() as u16, p.scale as u16, 1, w, h, if p.landscape { 0 } else { 2 }, 600, 600].iter().flat_map(|v| v.to_le_bytes()).collect();
    d.extend(0.3f64.to_le_bytes());
    d.extend(0.3f64.to_le_bytes());
    d.extend(u16b(1));
    s.rec(0x00A1, &d); // SETUP
}

/// A rule as an .xls file holds it: its kind, comparison, and the tokens of its values.
fn rule_tokens(cf: &CondFormat) -> Option<(u8, u8, Vec<u8>, Vec<u8>)> {
    if cf.range.r2 > 65535 || cf.range.c2 > 255 || cf.format.num_fmt.is_some() {
        return None;
    }
    let none = |_: &str| None;
    let enc = Encoder { sheet: &none, base: Some((cf.range.r1, cf.range.c1)), name: &|_| None };
    let tokens = |f: &str| crate::formula::parse(f).ok().and_then(|e| enc.encode(&e));
    let value = |v: &str| match v.strip_prefix('=') {
        Some(f) => tokens(f),
        None if v.parse::<f64>().is_ok() => tokens(v),
        None => tokens(&format!("\"{}\"", v.replace('"', "\"\""))),
    };
    let first = format!("{}{}", crate::address::col_to_letters(cf.range.c1), cf.range.r1 + 1);
    let all = {
        let (a, b) = (&cf.range, crate::address::col_to_letters);
        format!("${}${}:${}${}", b(a.c1), a.r1 + 1, b(a.c2), a.r2 + 1)
    };
    // rules old files don't have become the formula that says the same
    let formula = match &cf.rule {
        CfRule::CellIs { op, v1, v2 } => {
            let k = ["between", "not between", "=", "<>", ">", "<", ">=", "<="].iter().position(|o| o == op)? as u8 + 1;
            return Some((1, k, value(v1)?, if k <= 2 { value(v2)? } else { vec![] }));
        }
        // (EDATE, which the usual formula has, can't be in an old file's rules)
        CfRule::Date(p) if p == "lastMonth" || p == "nextMonth" => {
            let by = if p == "lastMonth" { "-1" } else { "+1" };
            format!("YEAR({0})*12+MONTH({0})=YEAR(TODAY())*12+MONTH(TODAY()){1}", first, by)
        }
        r => crate::condfmt::as_formula(r, &first, &all)?,
    };
    Some((2, 0, tokens(&formula)?, vec![]))
}

/// Which of a sheet's conditional formats can be kept: up to three on the same cells.
pub fn kept_rules(sh: &Sheet) -> Vec<usize> {
    let mut count: HashMap<(u32, u32, u32, u32), u32> = HashMap::new();
    (0..sh.cond_formats.len())
        .filter(|i| {
            let r = sh.cond_formats[*i].range;
            rule_tokens(&sh.cond_formats[*i]).is_some() && {
                let n = count.entry((r.r1, r.c1, r.r2, r.c2)).or_default();
                *n += 1;
                *n <= 3
            }
        })
        .collect()
}

fn cond_formats(sh: &Sheet, pal: &mut Palette) -> Vec<u8> {
    let mut out = Buf(vec![]);
    let mut blocks: Vec<(crate::address::Range, Vec<usize>)> = vec![];
    for i in kept_rules(sh) {
        let r = sh.cond_formats[i].range;
        match blocks.iter_mut().find(|b| b.0 == r) {
            Some(b) => b.1.push(i),
            None => blocks.push((r, vec![i])),
        }
    }
    for (n, (r, rules)) in blocks.iter().enumerate() {
        let area = [u16b(r.r1 as u16), u16b(r.r2 as u16), u16b(r.c1 as u16), u16b(r.c2 as u16)].concat();
        out.rec(0x01B0, &[u16b(rules.len() as u16).to_vec(), u16b((n as u16 + 1) << 1).to_vec(), area.clone(), u16b(1).to_vec(), area].concat());
        for i in rules {
            let cf = &sh.cond_formats[*i];
            let Some((kind, op, a, b)) = rule_tokens(cf) else { continue };
            let f = &cf.format;
            // everything is left as it is, but for what the format changes
            let mut flags: u32 = 0x003F_FFFF;
            let mut body: Vec<u8> = vec![];
            let edges = &f.borders;
            if f.font_color.is_some() || f.bold || f.italic || f.strike || f.underline != Underline::None {
                flags |= 1 << 26;
                let mut d = vec![0u8; 118];
                let mut put = |at: usize, v: u32| d[at..at + 4].copy_from_slice(&v.to_le_bytes());
                put(64, u32::MAX);
                put(68, (f.italic as u32) << 1 | (f.strike as u32) << 7);
                put(72, if f.bold { 700 } else { 400 });
                put(76, match f.underline { Underline::None => 0, Underline::Double | Underline::DoubleAccounting => 2, _ => 1 });
                put(80, f.font_color.map(|c| pal.idx(c) as u32).unwrap_or(u32::MAX));
                put(88, 0x18 | if f.bold || f.italic { 0 } else { 2 } | if f.strike { 0 } else { 0x80 });
                put(92, 1);
                put(96, (f.underline == Underline::None) as u32);
                put(100, !(f.bold || f.italic) as u32);
                d[116] = 1;
                body.extend(d);
            }
            if edges.iter().any(|b| b.style != BorderStyle::None) {
                flags |= 1 << 28;
                let (mut x, mut y) = (0u32, 0u32);
                for (k, b) in edges.iter().enumerate() {
                    if b.style == BorderStyle::None {
                        continue;
                    }
                    flags &= !(1 << (10 + k));
                    let c = pal.idx(b.color) as u32;
                    x |= border_code(b) << (4 * k);
                    match k {
                        0 => x |= c << 16,
                        1 => x |= c << 23,
                        2 => y |= c,
                        _ => y |= c << 7,
                    }
                }
                body.extend(x.to_le_bytes());
                body.extend(y.to_le_bytes());
            }
            if let Some(c) = f.fill {
                flags |= 1 << 29;
                flags &= !(1 << 18 | 1 << 16);
                body.extend(u16b(1 << 10));
                body.extend(u16b(pal.idx(c) << 7 | 64));
            }
            let mut d = vec![kind, op];
            d.extend(u16b(a.len() as u16));
            d.extend(u16b(b.len() as u16));
            d.extend(flags.to_le_bytes());
            d.extend(u16b(0));
            d.extend(body);
            d.extend(a);
            d.extend(b);
            out.rec(0x01B1, &d);
        }
    }
    out.0
}
