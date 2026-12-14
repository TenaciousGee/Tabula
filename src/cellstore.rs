//! Cell storage for a sheet.
//!
//! Cells are kept in blocks of 256 rows, each shared through an `Arc`. Copying a sheet (for
//! undo) copies only the block pointers; changing a cell copies just the block it is in.
//! The store also records which cells were changed, so recalculation can start from them,
//! and keeps the used area cached so it isn't recomputed on every screen refresh.

use crate::workbook::Cell;
use std::collections::BTreeMap;
use std::ops::{Bound, RangeBounds};
use std::sync::{Arc, Mutex};

const SHIFT: u32 = 8;
/// Beyond this many logged changes, recalculation treats the sheet as wholly changed.
const TOUCH_LIMIT: usize = 200_000;

type Block = BTreeMap<(u32, u32), Cell>;

#[derive(Clone, Copy, Debug, Default, PartialEq)]
struct Extents {
    data: (u32, u32),
    used: (u32, u32),
}

#[derive(Default)]
pub struct CellStore {
    blocks: BTreeMap<u32, Arc<Block>>,
    len: usize,
    touched: Vec<(u32, u32)>,
    overflow: bool,
    ext: Mutex<Option<Extents>>,
}

impl Clone for CellStore {
    fn clone(&self) -> Self {
        CellStore { blocks: self.blocks.clone(), len: self.len, touched: self.touched.clone(), overflow: self.overflow, ext: Mutex::new(*self.ext.lock().unwrap()) }
    }
}

impl std::fmt::Debug for CellStore {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "CellStore({} cells)", self.len)
    }
}

fn bound_row(b: Bound<&(u32, u32)>) -> Bound<u32> {
    match b {
        Bound::Included(k) | Bound::Excluded(k) => Bound::Included(k.0 >> SHIFT),
        Bound::Unbounded => Bound::Unbounded,
    }
}

impl CellStore {
    pub fn new() -> Self {
        Self::default()
    }

    fn touch(&mut self, k: (u32, u32)) {
        if !self.overflow {
            if self.touched.len() >= TOUCH_LIMIT {
                self.overflow = true;
                self.touched = Vec::new();
            } else {
                self.touched.push(k);
            }
        }
        let mut e = self.ext.lock().unwrap();
        if let Some(x) = *e {
            // a change strictly inside the area can't move its edges
            let inside = |a: (u32, u32)| k.0 + 1 < a.0 && k.1 + 1 < a.1;
            if !(inside(x.data) && inside(x.used)) {
                *e = None;
            }
        }
    }

    /// Changes since the last call: the changed cells, or None if there were too many to list.
    pub fn take_touched(&mut self) -> Option<Vec<(u32, u32)>> {
        let t = std::mem::take(&mut self.touched);
        if std::mem::replace(&mut self.overflow, false) { None } else { Some(t) }
    }

    pub fn has_touched(&self) -> bool {
        self.overflow || !self.touched.is_empty()
    }

    /// Log the whole sheet as changed (after rows or columns move).
    pub fn mark_all_changed(&mut self) {
        self.overflow = true;
        self.touched = Vec::new();
        *self.ext.lock().unwrap() = None;
    }

    /// Forget logged changes (after loading a file, when everything is fresh).
    pub fn clear_touched(&mut self) {
        self.touched.clear();
        self.overflow = false;
    }

    pub fn len(&self) -> usize {
        self.len
    }

    pub fn is_empty(&self) -> bool {
        self.len == 0
    }

    pub fn get(&self, k: &(u32, u32)) -> Option<&Cell> {
        self.blocks.get(&(k.0 >> SHIFT)).and_then(|b| b.get(k))
    }

    pub fn contains_key(&self, k: &(u32, u32)) -> bool {
        self.get(k).is_some()
    }

    pub fn get_mut(&mut self, k: &(u32, u32)) -> Option<&mut Cell> {
        if !self.contains_key(k) {
            return None;
        }
        self.touch(*k);
        self.blocks.get_mut(&(k.0 >> SHIFT)).and_then(|b| Arc::make_mut(b).get_mut(k))
    }

    /// Change a formula's result without logging it as an edit (used by recalculation).
    pub fn set_value_quiet(&mut self, k: &(u32, u32), v: crate::value::Value) {
        if let Some(b) = self.blocks.get_mut(&(k.0 >> SHIFT)) {
            if let Some(c) = b.get(k) {
                if c.value == v {
                    return;
                }
            } else {
                return;
            }
            if let Some(c) = Arc::make_mut(b).get_mut(k) {
                c.value = v;
            }
        }
    }

    pub fn insert(&mut self, k: (u32, u32), v: Cell) -> Option<Cell> {
        self.touch(k);
        let old = Arc::make_mut(self.blocks.entry(k.0 >> SHIFT).or_default()).insert(k, v);
        if old.is_none() {
            self.len += 1;
        }
        old
    }

    pub fn remove(&mut self, k: &(u32, u32)) -> Option<Cell> {
        let bk = k.0 >> SHIFT;
        let b = self.blocks.get_mut(&bk)?;
        if !b.contains_key(k) {
            return None;
        }
        let old = Arc::make_mut(b).remove(k);
        if b.is_empty() {
            self.blocks.remove(&bk);
        }
        self.len -= 1;
        self.touch(*k);
        old
    }

    /// The cell at `k`, created if missing.
    pub fn entry_or_default(&mut self, k: (u32, u32)) -> &mut Cell {
        self.touch(k);
        let len = &mut self.len;
        let b = Arc::make_mut(self.blocks.entry(k.0 >> SHIFT).or_default());
        if !b.contains_key(&k) {
            *len += 1;
        }
        b.entry(k).or_default()
    }

    pub fn iter(&self) -> impl DoubleEndedIterator<Item = (&(u32, u32), &Cell)> {
        self.blocks.values().flat_map(|b| b.iter())
    }

    pub fn keys(&self) -> impl DoubleEndedIterator<Item = &(u32, u32)> {
        self.iter().map(|(k, _)| k)
    }

    pub fn values(&self) -> impl DoubleEndedIterator<Item = &Cell> {
        self.iter().map(|(_, v)| v)
    }

    /// Cells with keys in a (row, column) range, in order.
    pub fn range<R: RangeBounds<(u32, u32)> + Clone>(&self, r: R) -> impl DoubleEndedIterator<Item = (&(u32, u32), &Cell)> {
        let lo = bound_row(r.start_bound());
        let hi = bound_row(r.end_bound());
        self.blocks.range((lo, hi)).flat_map(move |(_, b)| b.range(r.clone()))
    }

    /// Change every cell (all are logged as changed).
    pub fn for_each_mut(&mut self, mut f: impl FnMut(&(u32, u32), &mut Cell)) {
        self.overflow = true;
        self.touched = Vec::new();
        *self.ext.lock().unwrap() = None;
        for b in self.blocks.values_mut() {
            for (k, c) in Arc::make_mut(b).iter_mut() {
                f(k, c);
            }
        }
    }

    /// Keep only the cells for which `f` returns true.
    pub fn retain(&mut self, mut f: impl FnMut(&(u32, u32), &Cell) -> bool) {
        let gone: Vec<(u32, u32)> = self.iter().filter(|(k, c)| !f(k, c)).map(|(k, _)| *k).collect();
        for k in gone {
            self.remove(&k);
        }
    }

    fn extents(&self) -> Extents {
        let mut e = self.ext.lock().unwrap();
        if let Some(x) = *e {
            return x;
        }
        let mut x = Extents::default();
        for ((r, c), cell) in self.iter() {
            let blank = cell.is_blank();
            if !blank {
                x.data.0 = x.data.0.max(r + 1);
                x.data.1 = x.data.1.max(c + 1);
            }
            if !blank || cell.style != 0 {
                x.used.0 = x.used.0.max(r + 1);
                x.used.1 = x.used.1.max(c + 1);
            }
        }
        *e = Some(x);
        x
    }

    /// Rows and columns holding values or formulas (as counts from A1).
    pub fn data_extent(&self) -> (u32, u32) {
        self.extents().data
    }

    /// Like data_extent, also counting formatted blank cells.
    pub fn used_extent(&self) -> (u32, u32) {
        self.extents().used
    }
}

impl IntoIterator for CellStore {
    type Item = ((u32, u32), Cell);
    type IntoIter = std::vec::IntoIter<((u32, u32), Cell)>;
    fn into_iter(self) -> Self::IntoIter {
        let mut out = Vec::with_capacity(self.len);
        for (_, b) in self.blocks {
            match Arc::try_unwrap(b) {
                Ok(b) => out.extend(b),
                Err(b) => out.extend(b.iter().map(|(k, v)| (*k, v.clone()))),
            }
        }
        out.into_iter()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::value::Value;

    fn cell(n: f64) -> Cell {
        Cell { value: Value::Number(n), ..Default::default() }
    }

    #[test]
    fn store_basics() {
        let mut s = CellStore::new();
        for r in (0..2000).rev() {
            s.insert((r, r % 7), cell(r as f64));
        }
        assert_eq!(s.len(), 2000);
        assert_eq!(s.iter().next().unwrap().0, &(0, 0));
        let row: Vec<_> = s.range((300, 0)..=(300, 10)).map(|(k, _)| *k).collect();
        assert_eq!(row, vec![(300, 300 % 7)]);
        let back: Vec<_> = s.range(..=(600, 0)).rev().take(2).map(|(k, _)| *k).collect();
        assert_eq!(back, vec![(599, 599 % 7), (598, 598 % 7)]);
        assert_eq!(s.data_extent(), (2000, 7));
        let snap = s.clone();
        s.get_mut(&(5, 5)).unwrap().value = Value::Number(-1.0);
        assert_eq!(snap.get(&(5, 5)).unwrap().value, Value::Number(5.0));
        s.remove(&(1999, 1999 % 7));
        assert_eq!(s.data_extent(), (1999, 7));
        assert_eq!(s.len(), 1999);
        let t = s.take_touched().unwrap();
        assert!(t.contains(&(5, 5)) && t.contains(&(1999, 1999 % 7)));
        *s.entry_or_default((5000, 2)) = cell(3.0);
        assert_eq!(s.len(), 2000);
        assert_eq!(s.data_extent(), (5001, 7));
        s.retain(|k, _| k.0 < 10);
        assert_eq!(s.len(), 10);
    }
}
