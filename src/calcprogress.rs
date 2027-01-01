//! Progress of a recalculation, for the "Calculating (N threads): 37%" indicator in the status bar.
//!
//! The engine reports how many formulas it has to calculate, how many are done, and which worker
//! threads have taken part in the current batch. The interface reads `snapshot()` a few times a
//! second while a long recalculation runs on a background thread. `cancel()` asks the engine to
//! stop between batches (Esc), as Excel does.

use std::cell::Cell;
use std::sync::atomic::{AtomicBool, AtomicU64, AtomicUsize, Ordering::Relaxed};

/// Stack size for threads that calculate (deeply nested on-demand formulas need room).
pub const STACK: usize = 256 << 20;

static ACTIVE: AtomicBool = AtomicBool::new(false);
/// Still working out which formulas to calculate and in what order (before the first batch).
static PREPARING: AtomicBool = AtomicBool::new(false);
static CANCEL: AtomicBool = AtomicBool::new(false);
static TOTAL: AtomicUsize = AtomicUsize::new(0);
static DONE: AtomicUsize = AtomicUsize::new(0);
/// One bit per worker thread that has calculated something in the current batch.
static THREADS: AtomicU64 = AtomicU64::new(0);

thread_local! {
    static LOCAL: Cell<usize> = const { Cell::new(0) };
}

/// A recalculation is starting.
pub fn begin() {
    TOTAL.store(0, Relaxed);
    DONE.store(0, Relaxed);
    THREADS.store(0, Relaxed);
    PREPARING.store(true, Relaxed);
    ACTIVE.store(true, Relaxed);
}

/// The recalculation has finished.
pub fn finish() {
    ACTIVE.store(false, Relaxed);
}

/// More formulas to calculate (each round of spilled-array follow-ups adds its own).
pub fn add_total(n: usize) {
    TOTAL.fetch_add(n, Relaxed);
}

/// A batch of formulas that can be calculated together (one dependency level) is starting.
pub fn batch_start() -> usize {
    PREPARING.store(false, Relaxed);
    THREADS.store(0, Relaxed);
    DONE.load(Relaxed)
}

/// The batch that started at `base` has finished `n` formulas.
pub fn batch_end(base: usize, n: usize) {
    DONE.store(base + n, Relaxed);
}

fn thread_bit() -> u64 {
    match rayon::current_thread_index() {
        Some(i) => 1u64 << (i % 63),
        None => 1u64 << 63,
    }
}

/// One formula calculated on this thread. Counts are gathered per thread and added in groups,
/// so many threads don't fight over the same counter.
#[inline]
pub fn tick() {
    LOCAL.with(|l| {
        let n = l.get() + 1;
        if n >= 32 {
            DONE.fetch_add(n, Relaxed);
            THREADS.fetch_or(thread_bit(), Relaxed);
            l.set(0);
        } else {
            l.set(n);
        }
    });
}

/// One formula calculated, counted straight away (for small batches of slow formulas).
#[inline]
pub fn tick_now() {
    DONE.fetch_add(1, Relaxed);
    THREADS.fetch_or(thread_bit(), Relaxed);
}

/// Formulas calculated one after another on the calling thread.
pub fn single_thread() {
    THREADS.store(thread_bit(), Relaxed);
}

/// The threads taking part are about to change (a batch moving from one thread to several).
pub fn reset_threads() {
    THREADS.store(0, Relaxed);
}

/// Asks a running recalculation to stop as soon as it can.
pub fn cancel() {
    CANCEL.store(true, Relaxed);
}

/// Clears a cancel request (before a new recalculation the interface starts).
pub fn reset_cancel() {
    CANCEL.store(false, Relaxed);
}

pub fn cancelled() -> bool {
    CANCEL.load(Relaxed)
}

pub fn active() -> bool {
    ACTIVE.load(Relaxed)
}

/// Threads in use and how far through the recalculation we are (0 to 1), while one runs
/// (and the formulas are being calculated, not still being put in order).
pub fn snapshot() -> Option<(usize, f32)> {
    if !active() || PREPARING.load(Relaxed) {
        return None;
    }
    let total = TOTAL.load(Relaxed);
    let done = DONE.load(Relaxed);
    let f = if total == 0 { 0.0 } else { (done as f32 / total as f32).clamp(0.0, 0.99) };
    let threads = (THREADS.load(Relaxed).count_ones() as usize).max(1);
    Some((threads, f))
}

/// True while a recalculation works out which formulas need calculating, before any are.
pub fn preparing() -> bool {
    active() && PREPARING.load(Relaxed)
}

/// What the status bar says while a recalculation runs: "Calculating (4 threads)" and how
/// far through it is, or that it's still finding the formulas to calculate.
pub fn status() -> Option<(String, f32)> {
    if preparing() {
        return Some(("Preparing calculation".into(), 0.0));
    }
    snapshot().map(|(t, f)| (label(t), f))
}

/// "Calculating (4 threads)" for the status bar.
pub fn label(threads: usize) -> String {
    format!("Calculating ({} thread{})", threads, if threads == 1 { "" } else { "s" })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn labels() {
        assert_eq!(label(1), "Calculating (1 thread)");
        assert_eq!(label(8), "Calculating (8 threads)");
    }
}
