//! Legacy Excel 97-2003 (.xls, BIFF8): read via calamine; write natively (OLE2 compound file).
//! Formulas are written as their calculated values (BIFF8 has no XLOOKUP/IFS etc.).

use crate::value::{Value, XlError};
use crate::workbook::*;
use std::collections::HashMap;
use std::io::Write;
use std::path::Path;

pub fn read(path: &Path) -> Result<Workbook, String> {
    super::ods::read_calamine(path, false)
}

struct Buf(Vec<u8>);
impl Buf {
    fn rec(&mut self, id: u16, data: &[u8]) {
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

fn u16b(v: u16) -> [u8; 2] {
    v.to_le_bytes()
}

fn xl_string16(s: &str, max: usize) -> Vec<u8> {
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

fn bof(dt: u16) -> Vec<u8> {
    let mut v = Vec::new();
    v.extend_from_slice(&u16b(0x0600));
    v.extend_from_slice(&u16b(dt));
    v.extend_from_slice(&u16b(0x0DBB));
    v.extend_from_slice(&u16b(0x07CC));
    v.extend_from_slice(&0u32.to_le_bytes());
    v.extend_from_slice(&6u32.to_le_bytes());
    v
}

struct Palette {
    colors: Vec<u32>,
}
impl Palette {
    fn idx(&mut self, rgb: u32) -> u16 {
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
    }
}

pub fn write(wb: &Workbook, path: &Path) -> Result<Vec<String>, String> {
    let mut warnings = Vec::new();
    let mut pal = Palette { colors: vec![0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF] };
    // fonts and formats
    let mut font_keys: Vec<(String, u16, bool, bool, Underline, bool, u8, Option<u32>)> = Vec::new();
    let mut fmt_codes: Vec<String> = Vec::new();
    let mut xf_for_style: HashMap<u32, u16> = HashMap::new();
    let mut xfs: Vec<Vec<u8>> = Vec::new();
    let mut used: Vec<u32> = wb.sheets.iter().flat_map(|s| s.cells.values().map(|c| c.style)).collect();
    used.push(0);
    used.sort();
    used.dedup();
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
        let trot = if st.rotation >= 0 { st.rotation.min(90) as u8 } else { (90 + (-st.rotation).min(90)) as u8 };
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
        xf_for_style.insert(sid, 16 + xfs.len() as u16);
        xfs.push(x);
    }

    // ---- globals ----
    let mut g = Buf(Vec::new());
    g.rec(0x0809, &bof(0x0005));
    g.rec(0x00E1, &[0xB0, 0x04]); // INTERFACEHDR (codepage 1200)
    g.rec(0x00C1, &[0, 0]); // MMS
    g.rec(0x00E2, &[]); // INTERFACEEND
    let mut wa = xl_string16("Tabula", 100);
    wa.resize(112, b' ');
    g.rec(0x005C, &wa); // WRITEACCESS
    g.rec(0x0042, &u16b(1200)); // CODEPAGE
    g.rec(0x0161, &u16b(0)); // DSF
    g.rec(0x013D, &(0..wb.sheets.len() as u16).flat_map(|i| i.to_le_bytes()).collect::<Vec<u8>>()); // TABID
    g.rec(0x0019, &u16b(0)); // WINDOWPROTECT
    g.rec(0x0012, &u16b(0)); // PROTECT
    g.rec(0x0013, &u16b(0)); // PASSWORD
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
        g.rec(0x0031, &font_rec(DEFAULT_FONT, 110, false, false, Underline::None, false, 0, 0x7FFF));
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
    // 16 style XFs (15 + default cell XF at index 15)
    for i in 0..16 {
        let mut x = vec![0u8; 20];
        x[0..2].copy_from_slice(&u16b(0));
        if i < 15 {
            x[4..6].copy_from_slice(&u16b(0xFFF5));
            x[9] = if i == 0 { 0 } else { 0xF4 };
        } else {
            x[4..6].copy_from_slice(&u16b(0x0001));
            x[9] = 0;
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
    for sh in &wb.sheets {
        bs_pos.push(g.0.len() + 4);
        let mut d = vec![0u8; 6];
        d[4] = if sh.hidden { 1 } else { 0 };
        d.extend_from_slice(&xl_string8(&sh.name));
        g.rec(0x0085, &d);
    }
    g.rec(0x008C, &[0x2C, 0x01, 0x2C, 0x01]); // COUNTRY UK
    g.rec(0x000A, &[]);

    // ---- sheets ----
    let mut out = g.0;
    for (si, sh) in wb.sheets.iter().enumerate() {
        let off = out.len() as u32;
        out[bs_pos[si]..bs_pos[si] + 4].copy_from_slice(&off.to_le_bytes());
        let mut s = Buf(Vec::new());
        s.rec(0x0809, &bof(0x0010));
        let (rows, cols) = sh.used_extent();
        if rows > 65536 || cols > 256 {
            warnings.push(format!("'{}' exceeds the .xls limit of 65,536 rows x 256 columns; extra cells were dropped.", sh.name));
        }
        let rows = rows.min(65536);
        let cols = cols.min(256);
        s.rec(0x000D, &u16b(1)); // CALCMODE auto
        s.rec(0x000C, &u16b(100)); // CALCCOUNT
        s.rec(0x000F, &u16b(1)); // REFMODE A1
        s.rec(0x0011, &u16b(0)); // ITERATION
        s.rec(0x0010, &0.001f64.to_le_bytes()); // DELTA
        s.rec(0x005F, &u16b(1)); // SAVERECALC
        s.rec(0x002A, &u16b(0)); // PRINTHEADERS
        s.rec(0x002B, &u16b(0)); // PRINTGRIDLINES
        s.rec(0x0082, &u16b(1)); // GRIDSET
        let max_lvl_r = sh.row_outline.values().copied().max().unwrap_or(0);
        let max_lvl_c = sh.col_outline.values().copied().max().unwrap_or(0);
        let mut guts = Vec::new();
        for v in [0u16, 0, if max_lvl_r > 0 { max_lvl_r as u16 + 1 } else { 0 }, if max_lvl_c > 0 { max_lvl_c as u16 + 1 } else { 0 }] {
            guts.extend_from_slice(&v.to_le_bytes());
        }
        s.rec(0x0080, &guts); // GUTS
        s.rec(0x0225, &[0, 0, 0x2C, 0x01]); // DEFAULTROWHEIGHT 15pt
        s.rec(0x0081, &u16b(0x04C1)); // WSBOOL
        s.rec(0x0055, &u16b(8)); // DEFCOLWIDTH
        // COLINFO
        let mut colset: Vec<u32> = sh.col_widths.keys().chain(sh.hidden_cols.iter()).chain(sh.col_outline.keys()).copied().filter(|c| *c < 256).collect();
        colset.sort();
        colset.dedup();
        for c in colset {
            let w = sh.col_widths.get(&c).copied().unwrap_or(DEFAULT_COL_WIDTH);
            let chars = ((w - 5.0) / 7.0).max(0.0);
            let mut d = Vec::new();
            d.extend_from_slice(&u16b(c as u16));
            d.extend_from_slice(&u16b(c as u16));
            d.extend_from_slice(&u16b((chars * 256.0) as u16));
            d.extend_from_slice(&u16b(15));
            let lvl = *sh.col_outline.get(&c).unwrap_or(&0) as u16;
            d.extend_from_slice(&u16b((sh.hidden_cols.contains(&c) as u16) | (lvl.min(7) << 8)));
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
        s.rec(0x0200, &dim);
        // ROW records for custom rows
        let mut rowset: Vec<u32> = sh.row_heights.keys().chain(sh.hidden_rows.iter()).chain(sh.filtered_rows.iter()).chain(sh.row_outline.keys()).copied().filter(|r| *r < 65536).collect();
        rowset.sort();
        rowset.dedup();
        for r in rowset {
            let h = sh.row_heights.get(&r).copied();
            let mut d = Vec::new();
            d.extend_from_slice(&u16b(r as u16));
            d.extend_from_slice(&u16b(0));
            d.extend_from_slice(&u16b(cols.max(1) as u16));
            let twips = h.map(|px| (px * 15.0) as u16).unwrap_or(300 | 0x8000);
            d.extend_from_slice(&u16b(twips));
            d.extend_from_slice(&u16b(0));
            d.extend_from_slice(&u16b(0));
            let lvl = *sh.row_outline.get(&r).unwrap_or(&0) as u16;
            let hidden = sh.hidden_rows.contains(&r) || sh.filtered_rows.contains(&r);
            let grbit = lvl.min(7) | ((hidden as u16) << 5) | ((h.is_some() as u16) << 6) | 0x0100;
            d.extend_from_slice(&u16b(grbit));
            d.extend_from_slice(&u16b(15));
            s.rec(0x0208, &d);
        }
        let mut formula_count = 0;
        for ((r, c), cell) in sh.cells.iter() {
            if *r >= 65536 || *c >= 256 {
                continue;
            }
            if cell.formula.is_some() {
                formula_count += 1;
            }
            let ixfe = *xf_for_style.get(&cell.style).unwrap_or(&15);
            let mut head = Vec::new();
            head.extend_from_slice(&u16b(*r as u16));
            head.extend_from_slice(&u16b(*c as u16));
            head.extend_from_slice(&u16b(ixfe));
            match &cell.value {
                Value::Number(n) => {
                    head.extend_from_slice(&n.to_le_bytes());
                    s.rec(0x0203, &head);
                }
                Value::Text(t) => {
                    head.extend_from_slice(&xl_string16(t, 4000));
                    s.rec(0x0204, &head);
                }
                Value::Bool(b) => {
                    head.extend_from_slice(&[*b as u8, 0]);
                    s.rec(0x0205, &head);
                }
                Value::Error(e) => {
                    let code = match e {
                        XlError::Null => 0x00,
                        XlError::Div0 => 0x07,
                        XlError::Value => 0x0F,
                        XlError::Ref => 0x17,
                        XlError::Name => 0x1D,
                        XlError::Num => 0x24,
                        _ => 0x2A,
                    };
                    head.extend_from_slice(&[code, 1]);
                    s.rec(0x0205, &head);
                }
                Value::Empty => {
                    if cell.style != 0 {
                        s.rec(0x0201, &head);
                    }
                }
            }
        }
        if formula_count > 0 {
            warnings.push(format!("'{}': {} formula(s) saved as values (the .xls format cannot store modern formulas). Save as .xlsx to keep formulas.", sh.name, formula_count));
        }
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
        if !sh.cond_formats.is_empty() {
            warnings.push(format!("Conditional formatting on '{}' is not saved in .xls by Tabula.", sh.name));
        }
        if !sh.validations.is_empty() {
            warnings.push(format!("Data validation on '{}' is not saved in .xls by Tabula. Save as .xlsx to keep it.", sh.name));
        }
        if !sh.comments.is_empty() {
            warnings.push(format!("Notes on '{}' are not saved in .xls by Tabula. Save as .xlsx to keep them.", sh.name));
        }
        if !sh.charts.is_empty() {
            warnings.push(format!("Charts on '{}' are not saved in .xls by Tabula. Save as .xlsx to keep them.", sh.name));
        }
        if !sh.pivots.is_empty() {
            warnings.push(format!("PivotTables on '{}' are saved as plain values in .xls.", sh.name));
        }
        s.rec(0x000A, &[]);
        out.extend_from_slice(&s.0);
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
    Ok(warnings)
}
