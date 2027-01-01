//! Cell storage for a sheet.
//!
//! Cells are kept in blocks of 256 rows, each shared through an `Arc`. Copying a sheet (for
//! undo) copies only the block pointers; changing a cell copies just the block it is in.
//! The store also records which cells were changed, so recalculation can start from them,
//! and keeps the used area cached so it isn't recomputed on every screen refresh.

use crate::workbook::Cell;
use rayon::prelude::*;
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

impl Extents {
    fn cover(&mut self, (r, c): (u32, u32), cell: &Cell) {
        let blank = cell.is_blank();
        if !blank {
            self.data = (self.data.0.max(r + 1), self.data.1.max(c + 1));
        }
        if !blank || cell.style != 0 {
            self.used = (self.used.0.max(r + 1), self.used.1.max(c + 1));
        }
    }
}

#[derive(Default)]
pub struct CellStore {
    blocks: BTreeMap<u32, Arc<Block>>,
    len: usize,
    touched: Vec<(u32, u32)>,
    overflow: bool,
    ext: Mutex<Option<Extents>>,
    /// Changes whenever the cells do, and never repeats: results worked out from the cells
    /// (conditional formatting) can be kept while it stays the same.
    version: u64,
}

fn next_version() -> u64 {
    static N: std::sync::atomic::AtomicU64 = std::sync::atomic::AtomicU64::new(1);
    N.fetch_add(1, std::sync::atomic::Ordering::Relaxed)
}

impl Clone for CellStore {
    fn clone(&self) -> Self {
        CellStore { blocks: self.blocks.clone(), len: self.len, touched: self.touched.clone(), overflow: self.overflow, ext: Mutex::new(*self.ext.lock().unwrap()), version: self.version }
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

    pub fn version(&self) -> u64 {
        self.version
    }

    fn touch(&mut self, k: (u32, u32)) {
        self.version = next_version();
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

    /// Cells whose value or formula differ from another copy of this store (an undo snapshot).
    /// Blocks the two copies still share are skipped, so this costs little. None if more than
    /// `limit` cells differ.
    pub fn differences(&self, other: &CellStore, limit: usize) -> Option<Vec<(u32, u32)>> {
        let mut out = Vec::new();
        let keys: std::collections::BTreeSet<u32> = self.blocks.keys().chain(other.blocks.keys()).copied().collect();
        for b in keys {
            let (x, y) = (self.blocks.get(&b), other.blocks.get(&b));
            if let (Some(x), Some(y)) = (x, y) {
                if Arc::ptr_eq(x, y) {
                    continue;
                }
            }
            let empty = Block::new();
            let (x, y) = (x.map(|a| a.as_ref()).unwrap_or(&empty), y.map(|a| a.as_ref()).unwrap_or(&empty));
            for (k, c) in x {
                match y.get(k) {
                    Some(d) if d.formula == c.formula && d.value == c.value => {}
                    _ => out.push(*k),
                }
            }
            for k in y.keys() {
                if !x.contains_key(k) {
                    out.push(*k);
                }
            }
            if out.len() > limit {
                return None;
            }
        }
        Some(out)
    }

    /// Calls `f` with each cell that differs in any way from another copy of this store, here and there.
    pub fn each_difference(&self, other: &CellStore, mut f: impl FnMut((u32, u32), Option<&Cell>, Option<&Cell>)) {
        let keys: std::collections::BTreeSet<u32> = self.blocks.keys().chain(other.blocks.keys()).copied().collect();
        let empty = Block::new();
        for b in keys {
            let (x, y) = (self.blocks.get(&b), other.blocks.get(&b));
            if x.zip(y).is_some_and(|(x, y)| Arc::ptr_eq(x, y)) {
                continue;
            }
            let (x, y) = (x.map(|a| a.as_ref()).unwrap_or(&empty), y.map(|a| a.as_ref()).unwrap_or(&empty));
            for (k, c) in x {
                let d = y.get(k);
                if d.is_none_or(|d| d.formula != c.formula || d.value != c.value || d.style != c.style) {
                    f(*k, Some(c), d);
                }
            }
            for (k, d) in y.iter().filter(|(k, _)| !x.contains_key(k)) {
                f(*k, None, Some(d));
            }
        }
    }

    /// Log a cell as changed (so the next recalculation looks at it).
    pub fn mark_changed(&mut self, k: (u32, u32)) {
        self.touch(k);
    }

    /// Changes logged so far, without clearing them (None if there were too many to list).
    pub fn peek_touched(&self) -> Option<&[(u32, u32)]> {
        if self.overflow { None } else { Some(&self.touched) }
    }

    pub fn has_touched(&self) -> bool {
        self.overflow || !self.touched.is_empty()
    }

    /// Log the whole sheet as changed (after rows or columns move).
    pub fn mark_all_changed(&mut self) {
        self.version = next_version();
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
        self.version = next_version();
        if !self.contains_key(k) {
            return None;
        }
        self.touch(*k);
        self.blocks.get_mut(&(k.0 >> SHIFT)).and_then(|b| Arc::make_mut(b).get_mut(k))
    }

    /// Change a formula's result without logging it as an edit (used by recalculation).
    pub fn set_value_quiet(&mut self, k: &(u32, u32), v: crate::value::Value) {
        self.version = next_version();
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

    /// A store holding these cells (a later duplicate replaces an earlier one), built block by
    /// block in one go: much quicker than inserting a large sheet's cells one at a time.
    pub fn from_cells(mut cells: Vec<((u32, u32), Cell)>) -> CellStore {
        // files list cells row by row, so this is normally already in order
        if !cells.windows(2).all(|w| w[0].0 < w[1].0) {
            cells.sort_by_key(|c| c.0);
        }
        // each block is built on whichever thread is free, noting how far its cells reach
        let built: Vec<(u32, Block, Extents)> = cells
            .par_chunk_by_mut(|a, b| a.0 .0 >> SHIFT == b.0 .0 >> SHIFT)
            .map(|run| {
                let mut x = Extents::default();
                for (k, c) in run.iter() {
                    x.cover(*k, c);
                }
                (run[0].0 .0 >> SHIFT, run.iter_mut().map(|(k, c)| (*k, std::mem::take(c))).collect(), x)
            })
            .collect();
        let mut ext = Extents::default();
        let mut len = 0;
        let mut blocks: BTreeMap<u32, Arc<Block>> = BTreeMap::new();
        for (bk, block, x) in built {
            ext.data = (ext.data.0.max(x.data.0), ext.data.1.max(x.data.1));
            ext.used = (ext.used.0.max(x.used.0), ext.used.1.max(x.used.1));
            len += block.len();
            blocks.insert(bk, Arc::new(block));
        }
        CellStore { blocks, len, touched: Vec::new(), overflow: false, ext: Mutex::new(Some(ext)), version: next_version() }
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
        self.version = next_version();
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
        for (k, cell) in self.iter() {
            x.cover(*k, cell);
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

#[cfg(test)]
mod bulk_tests {
    use super::*;
    use crate::value::Value;

    /// Building in one go gives the same store as inserting cells one at a time, including out
    /// of order, with duplicates, and the edges of the data and of the formatting.
    #[test]
    fn from_cells_matches_insert() {
        let mut cells = Vec::new();
        for i in 0..5000u32 {
            let k = ((i * 7919) % 1500, i % 9);
            cells.push((k, Cell { value: Value::Number(i as f64), ..Default::default() }));
        }
        cells.push(((9000, 20), Cell { style: 3, ..Default::default() }));
        let mut one = CellStore::new();
        for (k, c) in cells.clone() {
            one.insert(k, c);
        }
        let all = CellStore::from_cells(cells);
        assert_eq!(all.len(), one.len());
        assert_eq!(all.data_extent(), one.data_extent());
        assert_eq!(all.used_extent(), one.used_extent());
        assert_eq!(all.used_extent(), (9001, 21));
        for ((k, a), (j, b)) in all.iter().zip(one.iter()) {
            assert_eq!((k, &a.value, a.style), (j, &b.value, b.style));
        }
    }
}
