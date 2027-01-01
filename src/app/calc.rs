//! Recalculation on a background thread, with "Calculating (N threads): 37%" in the status bar.
//!
//! Every recalculation starts on a worker thread. Most finish within a moment, and the window
//! simply waits for them as before. One that takes longer carries on in the background: the
//! window keeps showing the workbook as it was (so it can still be scrolled and repainted), the
//! status bar shows the threads in use and the percentage done, editing waits until it's
//! finished, and Esc stops it (the next recalculation then calculates every formula, as Excel
//! does after an interrupted calculation).

use super::App;
use crate::State;
use slint::ComponentHandle;
use std::sync::mpsc::{Receiver, RecvTimeoutError};
use std::time::{Duration, Instant};
use tabula::calcprogress;
use tabula::workbook::Workbook;

/// How long the window waits for a recalculation before letting it run in the background.
const WAIT: Duration = Duration::from_millis(150);

#[derive(Clone, Copy, PartialEq)]
pub enum CalcKind {
    /// After a change (does nothing but note it in Manual mode).
    Auto,
    /// F9: what changed, whatever the calculation option.
    Now,
    /// Ctrl+Alt+F9: every formula.
    Full,
}

pub struct CalcJob {
    rx: Receiver<Workbook>,
    started: Instant,
    kind: CalcKind,
}

impl App {
    /// True while a long recalculation runs in the background.
    pub fn calculating(&self) -> bool {
        self.calc.is_some()
    }

    /// Recalculates the workbook, in the background if it takes more than a moment.
    pub fn run_calc(&mut self, kind: CalcKind) {
        // a change in Manual mode is only noted (no thread needed)
        if kind == CalcKind::Auto && self.wb.manual_calc {
            self.wb.recalc();
            return;
        }
        // one at a time: a recalculation still running is finished first
        self.wait_calc();
        calcprogress::reset_cancel();
        let t0 = Instant::now();
        // the copy the window shows meanwhile (cell data is shared, so this is cheap)
        let deps = std::mem::take(&mut self.wb.deps);
        let mut display = self.wb.clone();
        // the copy logs only what changes from here on, so it can be merged back afterwards
        for s in display.sheets.iter_mut() {
            s.cells.clear_touched();
        }
        let mut work = std::mem::replace(&mut self.wb, display);
        work.deps = deps;
        if tabula::profiling() {
            eprintln!("calc: copy for the window {:.2?}", t0.elapsed());
        }
        let (tx, rx) = std::sync::mpsc::channel();
        let spawned = std::thread::Builder::new().name("recalc".into()).stack_size(calcprogress::STACK).spawn(move || {
            match kind {
                CalcKind::Auto => work.recalc(),
                CalcKind::Now => work.recalc_now(),
                CalcKind::Full => work.recalc_full(),
            }
            let _ = tx.send(work);
        });
        if spawned.is_err() {
            // no thread: calculate here instead
            match kind {
                CalcKind::Auto => self.wb.recalc(),
                CalcKind::Now => self.wb.recalc_now(),
                CalcKind::Full => self.wb.recalc_full(),
            }
            return;
        }
        match rx.recv_timeout(WAIT) {
            Ok(wb) => {
                self.install_calc(wb);
                if tabula::profiling() {
                    eprintln!("calc: done in {:.2?}", t0.elapsed());
                }
            }
            Err(_) => {
                self.calc = Some(CalcJob { rx, started: Instant::now(), kind });
                self.show_calc_progress();
            }
        }
    }

    /// Waits for a background recalculation to finish (before closing, saving, or another one).
    pub fn wait_calc(&mut self) {
        // installing can start another round for cells changed meanwhile: wait for that too
        while let Some(job) = self.calc.take() {
            self.end_calc_display();
            if let Ok(wb) = job.rx.recv() {
                self.install_calc(wb);
            }
        }
    }

    /// Esc while calculating: stop as soon as the current batch of formulas is done.
    pub fn cancel_calc(&mut self) {
        if self.calc.is_some() {
            calcprogress::cancel();
            self.status = "Stopping the calculation…".into();
        }
    }

    /// Called a few times a second while a recalculation runs: moves the bar, and puts the
    /// results in place when it's done.
    pub fn poll_calc(&mut self) {
        let Some(job) = &self.calc else { return };
        match job.rx.recv_timeout(Duration::from_millis(0)) {
            Ok(wb) => {
                let job = self.calc.take().unwrap();
                let secs = job.started.elapsed().as_secs_f32() + WAIT.as_secs_f32();
                let stopped = calcprogress::cancelled();
                self.end_calc_display();
                self.status = if stopped {
                    "Calculation stopped. Press F9 to finish calculating.".into()
                } else {
                    let what = if job.kind == CalcKind::Full { "every formula" } else { "the workbook" };
                    format!("Calculated {} in {:.1} s", what, secs)
                };
                self.install_calc(wb);
                self.refresh();
            }
            Err(RecvTimeoutError::Timeout) => self.show_calc_progress(),
            Err(RecvTimeoutError::Disconnected) => {
                // the calculation thread failed: keep the workbook as shown, and mark it for F9
                self.calc = None;
                self.wb.calc_pending = true;
                self.wb.calc_interrupted = true;
                self.end_calc_display();
                self.status = "Calculation failed. Press F9 to try again.".into();
                self.refresh();
            }
        }
    }

    /// Puts the calculated results into the workbook being shown. Everything else stays as it
    /// is in the window (the selection, scrolling, column widths and any other change made after
    /// the recalculation started). Cells changed meanwhile are kept and calculated next.
    fn install_calc(&mut self, mut work: Workbook) {
        calcprogress::reset_cancel();
        let shown = &mut self.wb;
        let mut again = false;
        if work.sheets.len() == shown.sheets.len() {
            for (w, s) in work.sheets.iter_mut().zip(shown.sheets.iter_mut()) {
                let mut cells = std::mem::take(&mut w.cells);
                match s.cells.peek_touched().map(|t| t.to_vec()) {
                    Some(changed) => {
                        for k in &changed {
                            match s.cells.get(k).cloned() {
                                Some(c) => {
                                    cells.insert(*k, c);
                                }
                                None => {
                                    cells.remove(k);
                                }
                            }
                        }
                        again |= !changed.is_empty();
                    }
                    None => {
                        // too many changes to list: keep the cells shown and calculate them all
                        cells = std::mem::take(&mut s.cells);
                        cells.mark_all_changed();
                        again = true;
                    }
                }
                s.cells = cells;
                s.spill = std::mem::take(&mut w.spill);
                s.spill_src = std::mem::take(&mut w.spill_src);
            }
            shown.deps = std::mem::take(&mut work.deps);
            shown.circular = work.circular;
            shown.circular_cells = std::mem::take(&mut work.circular_cells);
            shown.calc_pending = work.calc_pending;
            shown.calc_interrupted = work.calc_interrupted;
        } else {
            // sheets were added or removed meanwhile: calculate everything again
            shown.calc_interrupted = true;
            shown.calc_pending = true;
            again = true;
        }
        tabula::names::follow_charts(&mut self.wb);
        self.recheck_circles();
        // (not after Esc: the rest waits for F9)
        if again && self.calc.is_none() && !self.wb.calc_interrupted {
            self.run_calc(CalcKind::Auto);
        }
    }

    fn show_calc_progress(&self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let (text, f) = calcprogress::status().unwrap_or(("Preparing calculation".into(), 0.0));
        st.set_calculating(true);
        st.set_busy(true);
        st.set_busy_text(text.into());
        st.set_busy_progress(f);
    }

    fn end_calc_display(&self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        st.set_calculating(false);
        // a file opening or saving keeps its own bar
        if self.job.is_none() {
            st.set_busy(false);
            st.set_busy_text("".into());
            st.set_busy_progress(0.0);
        }
    }
}
