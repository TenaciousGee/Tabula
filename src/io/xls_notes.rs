//! What's drawn on a sheet in .xls files: the arrows of filters, charts, and notes. Each note is a text
//! box in the sheet's drawing, with its text and the cell it
//! belongs to in records of their own.

use super::xls::{Buf, xl_string16};
use crate::workbook::{Comment, Sheet, Workbook};

/// Notes that can be held: on cells the format has, and not too long.
fn fits(k: &(u32, u32), c: &Comment) -> bool {
    k.0 < 65536 && k.1 < 256 && c.text.encode_utf16().count() <= 32767
}

pub fn all_fit(sh: &Sheet) -> bool {
    sh.comments.iter().all(|(k, c)| fits(k, c))
}

fn notes(sh: &Sheet) -> impl Iterator<Item = (&(u32, u32), &Comment)> {
    sh.comments.iter().filter(|(k, c)| fits(k, c))
}

/// How many shapes a sheet has: its filter's arrows, then its charts and its notes.
fn count(wb: &Workbook, sh: &Sheet) -> usize {
    if super::xls_charts::is_chart_sheet(wb, sh) {
        return 0;
    }
    super::xls_filters::arrows(sh).len() + super::xls_charts::kept(wb, sh).count() + notes(sh).count()
}

/// Shapes are numbered in blocks of 1024, each belonging to one sheet.
const BLOCK: usize = 1024;

/// How many blocks a sheet's shapes take: those above and the group they're in.
fn blocks(wb: &Workbook, sh: &Sheet) -> usize {
    match count(wb, sh) {
        0 => 0,
        n => (n + 1).div_ceil(BLOCK),
    }
}

/// One piece of a drawing: its version and instance, kind and contents.
fn piece(ver: u16, inst: u16, kind: u16, data: &[u8]) -> Vec<u8> {
    let mut v = (ver | inst << 4).to_le_bytes().to_vec();
    v.extend(kind.to_le_bytes());
    v.extend((data.len() as u32).to_le_bytes());
    v.extend(data);
    v
}

/// The start of a piece that holds others, `len` bytes of them.
fn holder(kind: u16, len: usize) -> Vec<u8> {
    let mut v = vec![0x0F, 0];
    v.extend(kind.to_le_bytes());
    v.extend((len as u32).to_le_bytes());
    v
}

fn words(v: &[u32]) -> Vec<u8> {
    v.iter().flat_map(|x| x.to_le_bytes()).collect()
}

fn shorts(v: &[u16]) -> Vec<u8> {
    v.iter().flat_map(|x| x.to_le_bytes()).collect()
}

fn props(v: &[(u16, u32)]) -> Vec<u8> {
    let d: Vec<u8> = v.iter().flat_map(|(k, x)| [k.to_le_bytes().to_vec(), x.to_le_bytes().to_vec()].concat()).collect();
    piece(3, v.len() as u16, 0xF00B, &d)
}

/// What the workbook's drawings have in common (MSODRAWINGGROUP), if there are any.
pub(super) fn write_group(g: &mut Buf, wb: &Workbook) {
    let drawn: Vec<(usize, usize)> = wb.sheets.iter().map(|s| (count(wb, s), blocks(wb, s))).filter(|x| x.0 > 0).collect();
    if drawn.is_empty() {
        return;
    }
    let mut ids = vec![];
    let mut last = 0;
    for (d, (n, b)) in drawn.iter().enumerate() {
        for k in 0..*b {
            let used = (n + 1 - k * BLOCK).min(BLOCK);
            ids.push((d as u32 + 1, used as u32));
            last = ids.len() * BLOCK + used - 1;
        }
    }
    let mut d = words(&[last as u32, ids.len() as u32 + 1, drawn.iter().map(|x| x.0 as u32 + 1).sum(), drawn.len() as u32]);
    d.extend(ids.iter().flat_map(|(a, b)| words(&[*a, *b])));
    let inside = [piece(0, 0, 0xF006, &d), props(&[(0x00BF, 0x0008_0008), (0x0181, 0x0800_0009), (0x01C0, 0x0800_0040)]), piece(0, 4, 0xF11E, &words(&[0x0800_000D, 0x0800_000C, 0x0800_0017, 0x1000_00F7]))].concat();
    g.rec(0x00EB, &[holder(0xF000, inside.len()), inside].concat());
}

/// A sheet's notes. `before` counts the blocks of shape numbers the sheets before it took, and
/// `drawing` is this sheet's place among those with notes (from 1).
fn write_sheet(s: &mut Buf, wb: &Workbook, sh: &Sheet, drawing: u16, before: usize, streams: &[Vec<u8>]) {
    let list: Vec<_> = notes(sh).collect();
    let arrows = super::xls_filters::arrows(sh);
    let charts: Vec<_> = super::xls_charts::kept(wb, sh).collect();
    // (notes come after the arrows and the charts)
    let drops = arrows.len() + charts.len();
    let id = |k: usize| ((before + 1) * BLOCK + k) as u32;
    let shape = |k: usize, r: u32, c: u32, cm: &Comment| -> Vec<u8> {
        // beside the cell, a little above, and tall enough for its text
        let lines: usize = cm.text.split('\n').map(|l| l.chars().count() / 24 + 1).sum();
        let tall = (lines as u32 + 1).clamp(4, 24);
        let c1 = if c < 252 { c + 1 } else { c - 3 };
        let r1 = r.saturating_sub(1).min(65535 - tall);
        let hidden = if cm.visible { 0 } else { 2 };
        let inside = [
            piece(2, 202, 0xF00A, &words(&[id(k), 0x0A00])),
            props(&[
                (0x0080, 0),
                (0x0085, 0),
                (0x0087, 0),
                (0x00BF, 0x0008_0008),
                (0x0158, 0),
                (0x0181, 0x0800_0050),
                (0x0183, 0x0800_0050),
                (0x01BF, 0x0010_0010),
                (0x01C0, 0x0800_0040),
                (0x01FF, 0x0008_0008),
                (0x0201, 0),
                (0x0203, 0x0800_0000),
                (0x023F, 0x0003_0003),
                (0x03BF, 0x000A_0000 | hidden),
            ]),
            piece(0, 0, 0xF010, &shorts(&[3, c1 as u16, 240, r1 as u16, 100, c1 as u16 + 2, 496, (r1 + tall) as u16, 10])),
            piece(0, 0, 0xF011, &[]),
        ]
        .concat();
        // (the box for the text comes in a record after)
        [holder(0xF004, inside.len() + 8), inside].concat()
    };
    let arrow = |k: usize, r: u32, c: u32| -> Vec<u8> {
        let inside = [
            piece(2, 201, 0xF00A, &words(&[id(k), 0x0A00])),
            props(&[(0x007F, 0x0104_0104), (0x00BF, 0x0008_0008), (0x01BF, 0x0001_0000), (0x01FF, 0x0008_0000), (0x03BF, 0x000A_0000)]),
            piece(0, 0, 0xF010, &shorts(&[1, c as u16, 0, r as u16, 0, c as u16 + 1, 0, r as u16 + 1, 0])),
            piece(0, 0, 0xF011, &[]),
        ]
        .concat();
        [holder(0xF004, inside.len()), inside].concat()
    };
    let chart = |k: usize, c: &crate::chart::Chart| -> Vec<u8> {
        let inside = [
            piece(2, 201, 0xF00A, &words(&[id(k), 0x0A00])),
            props(&[(0x007F, 0x0104_0104), (0x00BF, 0x0008_0008), (0x0181, 0x0800_004E), (0x0183, 0x0800_004D), (0x01BF, 0x0011_0010), (0x01C0, 0x0800_004D), (0x01FF, 0x0008_0008), (0x023F, 0x0002_0000), (0x03BF, 0x0008_0000)]),
            piece(0, 0, 0xF010, &shorts(&super::xls_charts::anchor(sh, c))),
            piece(0, 0, 0xF011, &[]),
        ]
        .concat();
        [holder(0xF004, inside.len()), inside].concat()
    };
    let shapes: Vec<Vec<u8>> = arrows.iter().enumerate().map(|(i, a)| arrow(i + 1, a.0, a.1)).chain(charts.iter().enumerate().map(|(i, c)| chart(arrows.len() + i + 1, c))).chain(list.iter().enumerate().map(|(i, (k, c))| shape(drops + i + 1, k.0, k.1, c))).collect();
    let first = {
        let group = [piece(1, 0, 0xF009, &[0; 16]), piece(2, 0, 0xF00A, &words(&[id(0), 5]))].concat();
        let group = [holder(0xF004, group.len()), group].concat();
        let all = group.len() + shapes.iter().map(|s| s.len()).sum::<usize>() + list.len() * 8;
        let about = piece(0, drawing, 0xF008, &words(&[shapes.len() as u32 + 1, id(shapes.len())]));
        [holder(0xF002, about.len() + 8 + all), about, holder(0xF003, all), group].concat()
    };
    for (i, a) in arrows.iter().enumerate() {
        s.rec(0x00EC, &if i == 0 { [first.clone(), shapes[0].clone()].concat() } else { shapes[i].clone() });
        // OBJ: a drop-down list, its scroll bar, and the list itself
        let mut o = shorts(&[0x15, 0x12, 0x14, i as u16 + 1, 0x2101]);
        o.extend([0; 12]);
        o.extend(shorts(&[0x0C, 0x14]));
        o.extend([0; 20]);
        o.extend(shorts(&[0x13, 0x10, 0, 0, 0, 0x0301, 0, if a.2 { 0x0A } else { 2 }, 0x14, 0x82]));
        o.extend([0; 4]);
        s.rec(0x005D, &o);
    }
    for (n, stream) in streams.iter().enumerate() {
        let i = n + arrows.len();
        s.rec(0x00EC, &if i == 0 { [first.clone(), shapes[0].clone()].concat() } else { shapes[i].clone() });
        // OBJ: a chart, whose own records follow
        let mut o = shorts(&[0x15, 0x12, 5, i as u16 + 1, 0x6011]);
        o.extend([0; 16]);
        s.rec(0x005D, &o);
        s.0.extend_from_slice(stream);
    }
    for (n, (_, cm)) in list.iter().enumerate() {
        let i = n + drops;
        let d = if i == 0 { [first.clone(), shapes[0].clone()].concat() } else { shapes[i].clone() };
        s.rec(0x00EC, &d); // MSODRAWING
        // OBJ: a note, its number, and an id of its own
        let mut o = shorts(&[0x15, 0x12, 0x19, i as u16 + 1, 0x4011]);
        o.extend([0; 12]);
        o.extend(shorts(&[0x0D, 0x16]));
        let mark = (drawing as u64) << 32 | i as u64 + 1;
        o.extend(mark.wrapping_mul(0x9E37_79B9_7F4A_7C15).to_le_bytes());
        o.extend((mark ^ 0x5441_4255_4C41).wrapping_mul(0xC2B2_AE3D_27D4_EB4F).to_le_bytes());
        o.extend([0; 10]);
        s.rec(0x005D, &o);
        s.rec(0x00EC, &piece(0, 0, 0xF00D, &[]));
        // TXO, then the text and its font in records that go on from it
        let u: Vec<u16> = cm.text.encode_utf16().collect();
        let mut t = shorts(&[0x0212, 0, 0, 0, 0, u.len() as u16, if u.is_empty() { 0 } else { 16 }]);
        t.extend([0; 4]);
        s.rec(0x01B6, &t);
        for part in u.chunks(4000) {
            let mut d = vec![1];
            d.extend(part.iter().flat_map(|c| c.to_le_bytes()));
            s.rec(0x003C, &d);
        }
        if !u.is_empty() {
            s.rec(0x003C, &shorts(&[0, 0, 0, 0, u.len() as u16, 0, 0, 0]));
        }
    }
    for (i, (k, cm)) in list.iter().enumerate() {
        let mut d = shorts(&[k.0 as u16, k.1 as u16, if cm.visible { 2 } else { 0 }, (i + drops) as u16 + 1]);
        // (nobody is a space: the name can't be empty)
        d.extend(xl_string16(if cm.author.is_empty() { " " } else { &cm.author }, 54));
        d.push(0);
        s.rec(0x001C, &d); // NOTE
    }
}

/// The arrows, charts and notes of sheet `si`.
pub(super) fn write(s: &mut Buf, wb: &Workbook, si: usize, charts: &[Vec<u8>]) {
    if count(wb, &wb.sheets[si]) == 0 {
        return;
    }
    let earlier = &wb.sheets[..si];
    let taken: Vec<usize> = earlier.iter().map(|s| blocks(wb, s)).collect();
    write_sheet(s, wb, &wb.sheets[si], taken.iter().filter(|b| **b > 0).count() as u16 + 1, taken.iter().sum(), charts);
}
