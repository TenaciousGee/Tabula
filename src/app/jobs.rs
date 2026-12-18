//! Opening and saving on a background thread, so the window stays responsive and a progress
//! bar (under the sheet tabs and scroll bar) can show how far it has got.

use super::{App, Pending};
use crate::State;
use slint::ComponentHandle;
use std::path::PathBuf;
use std::thread::JoinHandle;
use tabula::workbook::Workbook;

pub enum JobKind {
    Open(PathBuf),
    Save(PathBuf),
}

pub enum JobResult {
    Opened(Result<Workbook, String>),
    Saved(Result<Vec<String>, String>),
}

pub struct Job {
    pub kind: JobKind,
    pub handle: JoinHandle<JobResult>,
}

fn file_name(p: &std::path::Path) -> String {
    p.file_name().map(|n| n.to_string_lossy().to_string()).unwrap_or_else(|| p.display().to_string())
}

/// Opens a file on a background thread (used by the start-up window too).
pub fn spawn_open(p: PathBuf) -> JoinHandle<JobResult> {
    std::thread::spawn(move || {
        let r = tabula::io::open(&p);
        JobResult::Opened(r)
    })
}

impl App {
    pub fn busy(&self) -> bool {
        self.job.is_some()
    }

    fn show_busy(&self, text: &str) {
        let ui = self.ui();
        let st = ui.global::<State>();
        st.set_busy(!text.is_empty());
        st.set_busy_text(text.into());
        st.set_busy_progress(0.0);
    }

    /// Starts opening a workbook; it replaces the current one when it's ready.
    pub fn start_open(&mut self, p: &std::path::Path) {
        if self.busy() {
            self.status = "Please wait until the current file has finished.".into();
            return;
        }
        self.show_busy(&format!("Opening {}…", file_name(p)));
        self.job = Some(Job { kind: JobKind::Open(p.to_path_buf()), handle: spawn_open(p.to_path_buf()) });
    }

    /// Starts saving a copy of the workbook. Edits made while it saves are kept and mark the
    /// workbook as changed again.
    pub fn start_save(&mut self, path: &std::path::Path) -> bool {
        if self.busy() {
            self.status = "Please wait until the current file has finished.".into();
            return false;
        }
        let wb = self.wb.clone();
        let p = path.to_path_buf();
        self.saving_was_dirty = self.wb.dirty;
        self.wb.dirty = false;
        self.show_busy(&format!("Saving {}…", file_name(path)));
        let q = p.clone();
        self.job = Some(Job {
            kind: JobKind::Save(p),
            handle: std::thread::spawn(move || {
                let r = tabula::io::save(&wb, &q);
                drop(wb);
                JobResult::Saved(r)
            }),
        });
        true
    }

    /// Called a few times a second: moves the progress bar and finishes a job that's done.
    pub fn poll_job(&mut self) {
        let Some(job) = &self.job else { return };
        if !job.handle.is_finished() {
            let ui = self.ui();
            ui.global::<State>().set_busy_progress(tabula::progress::fraction());
            return;
        }
        let job = self.job.take().unwrap();
        tabula::progress::done();
        self.show_busy("");
        let result = job.handle.join().unwrap_or_else(|_| match job.kind {
            JobKind::Open(_) => JobResult::Opened(Err("Tabula ran into a problem reading this file.".into())),
            JobKind::Save(_) => JobResult::Saved(Err("Tabula ran into a problem writing this file.".into())),
        });
        match (job.kind, result) {
            (JobKind::Open(p), JobResult::Opened(r)) => self.finish_open(&p, r),
            (JobKind::Save(p), JobResult::Saved(r)) => self.finish_save(&p, r),
            _ => {}
        }
        self.refresh();
    }

    pub fn finish_open(&mut self, p: &std::path::Path, r: Result<Workbook, String>) {
        match r {
            Ok(wb) => {
                self.wb = wb;
                self.undo.clear();
                self.redo.clear();
                self.clip = None;
                self.marquee = false;
                self.tab_first = 0;
                self.add_recent(p);
                for i in 0..self.wb.sheets.len() {
                    if self.wb.sheets[i].autofilter.is_some() {
                        tabula::ops::apply_filters(&mut self.wb, i);
                    }
                }
                self.fix_active_visible();
                self.status = format!("Opened {}", p.display());
                self.note_links();
            }
            Err(e) => self.message("Tabula", &format!("Couldn't open {}.\n\n{}", p.display(), e)),
        }
    }

    fn finish_save(&mut self, path: &std::path::Path, r: Result<Vec<String>, String>) {
        match r {
            Ok(warnings) => {
                self.wb.path = Some(path.to_path_buf());
                self.add_recent(path);
                self.status = format!("Saved {}", path.display());
                if !warnings.is_empty() {
                    self.message("Saved with notes", &warnings.join("\n\n"));
                    // the close or exit waits until the notes have been read
                    self.after_save = None;
                }
                if let Some(p) = self.after_save.take() {
                    self.run_pending(p);
                }
            }
            Err(e) => {
                self.wb.dirty = self.wb.dirty || self.saving_was_dirty;
                self.after_save = None;
                self.message("Tabula", &format!("Couldn't save the file.\n\n{}", e));
            }
        }
    }

    /// Runs `p` once the save in progress has finished (or straight away if none is running).
    pub fn after_saving(&mut self, p: Pending) {
        if matches!(self.job, Some(Job { kind: JobKind::Save(_), .. })) {
            self.after_save = Some(p);
        } else {
            self.run_pending(p);
        }
    }

    /// True while a save is running (the window mustn't close then).
    pub fn saving(&self) -> bool {
        matches!(self.job, Some(Job { kind: JobKind::Save(_), .. }))
    }
}
