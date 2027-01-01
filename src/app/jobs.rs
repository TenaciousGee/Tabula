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
    /// Sheets going to another window or a file of their own.
    Send(super::sheets_ui::Sent),
    /// A file being read for Import Data.
    Import(PathBuf),
    /// Find Unused Data, and which version of the workbook it looks at.
    Review(u64),
}

pub enum JobResult {
    Opened(Result<Workbook, String>),
    Saved(Result<Vec<String>, String>),
    Sent(Result<(), String>),
    Read(Result<(Option<Vec<u8>>, Vec<tabula::import::Part>), String>),
    Reviewed(tabula::bloat::Report),
}

pub struct Job {
    pub kind: JobKind,
    pub handle: JoinHandle<JobResult>,
}

fn file_name(p: &std::path::Path) -> String {
    p.file_name().map(|n| n.to_string_lossy().to_string()).unwrap_or_else(|| p.display().to_string())
}

/// Opens a file on a background thread (used by the start-up window too).
pub fn spawn_open(p: PathBuf, password: Option<String>) -> JoinHandle<JobResult> {
    std::thread::Builder::new()
        .stack_size(tabula::calcprogress::STACK)
        .spawn(move || {
            let r = tabula::io::open_with(&p, password.as_deref());
            JobResult::Opened(r)
        })
        .expect("thread")
}

impl App {
    pub fn busy(&self) -> bool {
        self.job.is_some()
    }

    pub fn show_busy(&self, text: &str) {
        let ui = self.ui();
        let st = ui.global::<State>();
        st.set_busy(!text.is_empty());
        st.set_busy_text(text.into());
        st.set_busy_progress(0.0);
    }

    /// Starts opening a workbook; it replaces the current one when it's ready.
    pub fn start_open(&mut self, p: &std::path::Path) {
        self.start_open_with(p, None);
    }

    pub fn start_open_with(&mut self, p: &std::path::Path, password: Option<String>) {
        if self.busy() {
            self.status = "Please wait until the current file has finished.".into();
            return;
        }
        self.show_busy(&format!("Opening {}…", file_name(p)));
        self.job = Some(Job { kind: JobKind::Open(p.to_path_buf()), handle: spawn_open(p.to_path_buf(), password) });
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
            if self.calc.is_some() {
                // a recalculation's bar takes the place while it runs
                return;
            }
            let ui = self.ui();
            let st = ui.global::<State>();
            match (&job.kind, tabula::calcprogress::status()) {
                // the formulas of a file being opened: threads in use and how far through
                (JobKind::Open(p), Some((text, f))) => {
                    st.set_busy_text(format!("{}: {}", file_name(p), text).into());
                    st.set_busy_progress(f);
                }
                _ => st.set_busy_progress(tabula::progress::fraction()),
            }
            return;
        }
        let job = self.job.take().unwrap();
        tabula::progress::done();
        self.show_busy("");
        let result = job.handle.join().unwrap_or_else(|_| match job.kind {
            JobKind::Open(_) => JobResult::Opened(Err("Tabula ran into a problem reading this file.".into())),
            JobKind::Save(_) => JobResult::Saved(Err("Tabula ran into a problem writing this file.".into())),
            JobKind::Import(_) => JobResult::Read(Err("Tabula ran into a problem reading this file.".into())),
            JobKind::Review(_) => JobResult::Reviewed(Default::default()),
            JobKind::Send(_) => JobResult::Sent(Err("Tabula ran into a problem writing the sheets.".into())),
        });
        match (job.kind, result) {
            (JobKind::Open(p), JobResult::Opened(r)) => self.finish_open(&p, r),
            (JobKind::Save(p), JobResult::Saved(r)) => self.finish_save(&p, r),
            (JobKind::Import(p), JobResult::Read(r)) => self.finish_reading(&p, r),
            (JobKind::Review(rev), JobResult::Reviewed(r)) => self.finish_review(rev, r),
            (JobKind::Send(s), JobResult::Sent(r)) => self.finish_send(s, r),
            _ => {}
        }
        self.refresh();
    }

    pub fn finish_open(&mut self, p: &std::path::Path, r: Result<Workbook, String>) {
        match r {
            Ok(wb) => {
                self.lossy_ok = None;
                self.wb = wb;
                self.guard_due = false;
                self.unsaved_since = None;
                self.autosave_told = false;
                self.file_time = super::protect_ui::modified(p);
                self.undo.clear();
                self.redo.clear();
                self.clip = None;
                self.marquee = false;
                self.tab_first = 0;
                self.add_recent(p);
                // (filters show what they did when the file was saved, as in Excel, until reapplied)
                self.fix_active_visible();
                self.status = format!("Opened {}", p.display());
                self.note_links();
                if self.wb.sharing.is_some() && self.status.starts_with("Opened") {
                    self.status.push_str(". Whoever made it asks that it's opened to read only, or keeps changes for those with a password: use Save As to keep yours apart");
                }
            }
            Err(e) if e == tabula::crypt::NEEDED => self.ask_to_open(p, ""),
            Err(e) if e == tabula::crypt::WRONG => self.ask_to_open(p, &e),
            Err(e) => self.message("Tabula", &format!("Couldn't open {}.\n\n{}", p.display(), e)),
        }
    }

    fn finish_save(&mut self, path: &std::path::Path, r: Result<Vec<String>, String>) {
        let auto = std::mem::take(&mut self.autosaving);
        match r {
            Ok(warnings) => {
                self.file_time = super::protect_ui::modified(path);
                self.unsaved_since = None;
                self.autosave_told = false;
                let over = self.wb.path.as_deref() == Some(path);
                self.wb.path = Some(path.to_path_buf());
                self.add_recent(path);
                self.status = if auto { format!("Auto-saved at {}", chrono::Local::now().format("%H:%M")) } else { format!("Saved {}", path.display()) };
                let gone = std::mem::take(&mut self.wb.lost);
                // (nothing to say about what was agreed to beforehand)
                let kind = tabula::io::ext(path);
                if auto {
                    // (nothing would be lost, or it had been agreed to)
                } else if !gone.is_empty() && self.lossy_ok.as_deref() != Some(path) {
                    // a copy made with Save As: what Tabula couldn't take from the file it came from
                    let all: Vec<String> = gone.iter().chain(&warnings).map(|w| format!("•  {}", w)).collect();
                    self.message("Saved, but not everything", &format!("This file doesn't have:\n{}{}", all.join("\n"), if over { "" } else { "\n\nThe file it was opened from is as it was, and still has what was there." }));
                    self.lossy_ok = Some(path.to_path_buf());
                    self.after_save = None;
                } else if !warnings.is_empty() && !matches!(kind.as_str(), "xls" | "ods") {
                    self.message("Saved with notes", &warnings.join("\n\n"));
                    // the close or exit waits until the notes have been read
                    self.after_save = None;
                } else if !warnings.is_empty() && self.lossy_ok.as_deref() != Some(path) {
                    self.message("Saved, but not everything", &format!("This .{} file doesn't have:\n{}\n\nSave as an .xlsx file as well to keep all of this.", kind, warnings.iter().map(|w| format!("•  {}", w)).collect::<Vec<_>>().join("\n")));
                    self.lossy_ok = Some(path.to_path_buf());
                    // the close or exit waits until the notes have been read
                    self.after_save = None;
                }
                if let Some(p) = self.after_save.take() {
                    // (asks again if there have been changes since the save began)
                    self.request(p);
                }
            }
            Err(e) if auto && self.after_save.is_none() => {
                self.wb.dirty = true;
                self.status = format!("Couldn't auto-save: {}", e);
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
