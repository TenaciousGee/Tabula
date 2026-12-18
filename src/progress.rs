//! Progress of the file being opened or saved, for the progress bars.
//!
//! Loading and saving run on a background thread and report here; the interface reads
//! `fraction()` a few times a second. Steps that can be counted (cells converted, sheets
//! written) call `set`. Steps that can't (a library parsing or zipping the whole file)
//! call `phase` with an estimate of how long they'll take, and the bar creeps towards the
//! end of that step without reaching it until the step is done.

use std::sync::Mutex;
use std::time::Instant;

struct State {
    lo: f32,
    hi: f32,
    start: Instant,
    expected: f32,
    counted: Option<f32>,
}

static STATE: Mutex<Option<State>> = Mutex::new(None);

/// Starts a step that will take the bar from `lo` to `hi` (0 to 1) in about `secs` seconds.
pub fn phase(lo: f32, hi: f32, secs: f32) {
    if let Ok(mut g) = STATE.lock() {
        *g = Some(State { lo, hi, start: Instant::now(), expected: secs.max(0.05), counted: None });
    }
}

/// Sets the bar within the current step: `f` is how much of the step is done (0 to 1).
pub fn set(f: f32) {
    if let Ok(mut g) = STATE.lock() {
        if let Some(s) = g.as_mut() {
            s.counted = Some(f.clamp(0.0, 1.0));
        }
    }
}

/// How far through the whole job we are (0 to 1).
pub fn fraction() -> f32 {
    let Ok(g) = STATE.lock() else { return 0.0 };
    let Some(s) = g.as_ref() else { return 0.0 };
    let within = match s.counted {
        Some(f) => f,
        None => {
            let t = s.start.elapsed().as_secs_f32() / s.expected;
            // about 63% of the step at the expected time, never quite all of it
            1.0 - (-t).exp()
        }
    };
    s.lo + (s.hi - s.lo) * within.clamp(0.0, 0.97)
}

/// Clears the bar once the job is finished.
pub fn done() {
    if let Ok(mut g) = STATE.lock() {
        *g = None;
    }
}

/// Seconds a library is likely to take over a file of this size (calibrated on large .xlsx files).
pub fn estimate_secs(path: &std::path::Path, secs_per_mb: f32) -> f32 {
    let mb = std::fs::metadata(path).map(|m| m.len() as f32 / 1_048_576.0).unwrap_or(1.0);
    0.2 + mb * secs_per_mb
}
