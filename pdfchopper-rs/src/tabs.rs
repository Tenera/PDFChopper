use crate::pdf::{self, Source};
use crate::{ACCENT, Status};
use eframe::egui::{self, Button, ComboBox, DragValue, RichText, TextEdit, Ui};
use std::error::Error;
use std::path::{Path, PathBuf};

// shortcut: file dialogs and PDF work run on the UI thread, so huge files freeze the window
// briefly; move to a worker thread if that becomes noticeable.

fn pdf_dialog() -> rfd::FileDialog {
    rfd::FileDialog::new().add_filter("PDF", &["pdf"])
}

fn file_name(p: &Path) -> String {
    p.file_name().map_or(String::new(), |n| n.to_string_lossy().into_owned())
}

fn stem(p: &Path) -> String {
    p.file_stem().map_or(String::new(), |n| n.to_string_lossy().into_owned())
}

fn page_count(path: &Path, status: &mut Status) -> Option<u32> {
    match pdf::page_count(path) {
        Ok(0) => {
            status.err(format!("'{}' has no pages", file_name(path)));
            None
        }
        Ok(n) => Some(n as u32),
        Err(e) => {
            status.err(format!("Could not open '{}': {e}", file_name(path)));
            None
        }
    }
}

fn primary_button(ui: &mut Ui, text: &str, enabled: bool) -> bool {
    let b = Button::new(RichText::new(text).strong().color(egui::Color32::WHITE))
        .fill(ACCENT)
        .min_size(egui::vec2(120.0, 32.0));
    ui.add_enabled(enabled, b).clicked()
}

fn card(ui: &mut Ui, title: &str, add: impl FnOnce(&mut Ui)) {
    egui::Frame::group(ui.style())
        .corner_radius(10)
        .inner_margin(12)
        .show(ui, |ui| {
            ui.set_width(ui.available_width());
            ui.label(RichText::new(title).strong());
            ui.add_space(4.0);
            add(ui);
        });
}

fn run(status: &mut Status, ok: &str, r: Result<(), Box<dyn Error>>) {
    match r {
        Ok(()) => status.ok(ok),
        Err(e) => status.err(format!("Error: {e}")),
    }
}

// ---------- a picked file ----------

#[derive(Clone)]
pub struct Picked {
    path: PathBuf,
    pages: u32,
}

/// Single-file picker card. Returns true when a new file was picked.
fn file_card(ui: &mut Ui, title: &str, file: &mut Option<Picked>, status: &mut Status) -> bool {
    let mut changed = false;
    card(ui, title, |ui| {
        ui.horizontal(|ui| {
            let text = file.as_ref().map_or(String::new(), |f| f.path.display().to_string());
            let w = (ui.available_width() - 100.0).max(100.0);
            ui.add(
                TextEdit::singleline(&mut text.as_str())
                    .desired_width(w)
                    .hint_text("No file selected"),
            );
            if ui.button("Browse…").clicked() {
                if let Some(p) = pdf_dialog().pick_file() {
                    if let Some(pages) = page_count(&p, status) {
                        *file = Some(Picked { path: p, pages });
                        changed = true;
                    }
                }
            }
        });
        if let Some(f) = file {
            ui.weak(format!("{} · {} pages", file_name(&f.path), f.pages));
        }
    });
    changed
}

// ---------- page-range entries (merge / interleave / split) ----------

pub struct Entry {
    path: PathBuf,
    pages: u32,
    start: u32,
    end: u32,
}

impl Entry {
    fn new(path: PathBuf, pages: u32) -> Self {
        Self { path, pages, start: 1, end: pages }
    }
}

fn range_cells(ui: &mut Ui, start: &mut u32, end: &mut u32, pages: u32) {
    ui.add(DragValue::new(start).range(1..=*end));
    ui.add(DragValue::new(end).range(*start..=pages));
}

/// Row selection plus up/down/delete/clear buttons for a list of items.
fn list_buttons<T>(ui: &mut Ui, items: &mut Vec<T>, sel: &mut Option<usize>, reorderable: bool) {
    let i = sel.filter(|&i| i < items.len());
    if reorderable {
        if ui.add_enabled(i.is_some_and(|i| i > 0), Button::new("Up")).clicked() {
            let i = i.unwrap();
            items.swap(i, i - 1);
            *sel = Some(i - 1);
        }
        if ui.add_enabled(i.is_some_and(|i| i + 1 < items.len()), Button::new("Down")).clicked() {
            let i = i.unwrap();
            items.swap(i, i + 1);
            *sel = Some(i + 1);
        }
    }
    if ui.add_enabled(i.is_some(), Button::new("Delete")).clicked() {
        items.remove(i.unwrap());
        *sel = None;
    }
    if ui.add_enabled(!items.is_empty(), Button::new("Delete all")).clicked() {
        items.clear();
        *sel = None;
    }
}

fn entry_grid(ui: &mut Ui, id: &str, items: &mut [Entry], sel: &mut Option<usize>, full_path: bool) {
    if items.is_empty() {
        ui.weak("Nothing added yet. Use Add to get started.");
        return;
    }
    egui::ScrollArea::vertical().max_height(260.0).auto_shrink([false, true]).show(ui, |ui| {
        egui::Grid::new(id).striped(true).num_columns(4).min_col_width(60.0).show(ui, |ui| {
            for h in ["File", "Pages", "Start", "End"] {
                ui.label(RichText::new(h).strong());
            }
            ui.end_row();
            for (i, e) in items.iter_mut().enumerate() {
                let name = if full_path { e.path.display().to_string() } else { file_name(&e.path) };
                if ui.selectable_label(*sel == Some(i), name).clicked() {
                    *sel = Some(i);
                }
                ui.label(e.pages.to_string());
                range_cells(ui, &mut e.start, &mut e.end, e.pages);
                ui.end_row();
            }
        });
    });
}

// ---------- merge & interleave share a file list ----------

#[derive(Default)]
pub struct FileList {
    items: Vec<Entry>,
    sel: Option<usize>,
}

impl FileList {
    fn ui(
        &mut self,
        ui: &mut Ui,
        status: &mut Status,
        id: &str,
        action: &str,
        default_name: &str,
        run_fn: fn(&[Source], &Path) -> Result<(), Box<dyn Error>>,
    ) {
        ui.horizontal(|ui| {
            if ui.button("Add").clicked() {
                for p in pdf_dialog().pick_files().unwrap_or_default() {
                    if let Some(pages) = page_count(&p, status) {
                        self.items.push(Entry::new(p, pages));
                    }
                }
            }
            list_buttons(ui, &mut self.items, &mut self.sel, true);
        });
        entry_grid(ui, id, &mut self.items, &mut self.sel, true);
        ui.add_space(8.0);
        if primary_button(ui, action, self.items.len() > 1) {
            if let Some(out) = pdf_dialog().set_file_name(default_name).save_file() {
                let sources: Vec<Source> = self
                    .items
                    .iter()
                    .map(|e| Source { path: &e.path, start: e.start, end: e.end })
                    .collect();
                run(status, &format!("{action} completed successfully"), run_fn(&sources, &out));
            }
        }
    }
}

#[derive(Default)]
pub struct Merge(pub FileList);

impl Merge {
    pub fn ui(&mut self, ui: &mut Ui, status: &mut Status) {
        ui.label("Merge multiple PDF documents:");
        self.0.ui(ui, status, "merge", "Merge", "Merged.pdf", pdf::merge);
    }
}

#[derive(Default)]
pub struct Interleave(pub FileList);

impl Interleave {
    pub fn ui(&mut self, ui: &mut Ui, status: &mut Status) {
        ui.label("Interleave the pages of multiple PDF documents:");
        self.0.ui(ui, status, "interleave", "Interleave", "Interleaved.pdf", pdf::interleave);
    }
}

// ---------- split ----------

#[derive(Default)]
pub struct Split {
    file: Option<Picked>,
    extracts: Vec<Entry>,
    sel: Option<usize>,
}

impl Split {
    pub fn ui(&mut self, ui: &mut Ui, status: &mut Status) {
        if file_card(ui, "File to split", &mut self.file, status) {
            self.extracts.clear();
            self.sel = None;
        }
        ui.add_space(6.0);
        ui.label("Extracts:");
        ui.horizontal(|ui| {
            if ui.add_enabled(self.file.is_some(), Button::new("Add")).clicked() {
                if let (Some(f), Some(out)) = (&self.file, pdf_dialog().set_file_name("Extract.pdf").save_file()) {
                    if self.extracts.iter().any(|e| e.path == out) {
                        status.warn("A file with the same path is already in the list of extracts.");
                    } else {
                        self.extracts.push(Entry::new(out, f.pages));
                    }
                }
            }
            list_buttons(ui, &mut self.extracts, &mut self.sel, false);
        });
        entry_grid(ui, "split", &mut self.extracts, &mut self.sel, true);
        ui.add_space(8.0);
        let ready = self.file.is_some() && !self.extracts.is_empty();
        if primary_button(ui, "Split", ready) {
            let input = &self.file.as_ref().unwrap().path;
            let extracts: Vec<(&Path, u32, u32)> =
                self.extracts.iter().map(|e| (e.path.as_path(), e.start, e.end)).collect();
            run(status, "File split successfully", pdf::split(input, &extracts));
        }
    }
}

// ---------- rotate ----------

struct RotPart {
    pages: u32,
    start: u32,
    end: u32,
    turns: i64,
}

#[derive(Default)]
pub struct Rotate {
    file: Option<Picked>,
    parts: Vec<RotPart>,
    sel: Option<usize>,
}

impl Rotate {
    pub fn ui(&mut self, ui: &mut Ui, status: &mut Status) {
        if file_card(ui, "File to rotate pages in", &mut self.file, status) {
            self.parts.clear();
            self.sel = None;
        }
        ui.add_space(6.0);
        ui.label("Pages to rotate:");
        ui.horizontal(|ui| {
            if ui.add_enabled(self.file.is_some(), Button::new("Add")).clicked() {
                let pages = self.file.as_ref().unwrap().pages;
                self.parts.push(RotPart { pages, start: 1, end: pages, turns: 1 });
            }
            list_buttons(ui, &mut self.parts, &mut self.sel, false);
        });
        egui::ScrollArea::vertical().max_height(260.0).auto_shrink([false, true]).show(ui, |ui| {
            egui::Grid::new("rotate").striped(true).num_columns(3).min_col_width(60.0).show(ui, |ui| {
                for h in ["Start", "End", "Rotation (clockwise)"] {
                    ui.label(RichText::new(h).strong());
                }
                ui.end_row();
                for (i, p) in self.parts.iter_mut().enumerate() {
                    range_cells(ui, &mut p.start, &mut p.end, p.pages);
                    let r = ComboBox::from_id_salt(("rot", i))
                        .selected_text(format!("{}°", p.turns * 90))
                        .show_ui(ui, |ui| {
                            for t in 0..4 {
                                ui.selectable_value(&mut p.turns, t, format!("{}°", t * 90));
                            }
                        });
                    if r.response.clicked() {
                        self.sel = Some(i);
                    }
                    ui.end_row();
                }
            });
        });
        ui.add_space(8.0);
        let ready = self.file.is_some() && !self.parts.is_empty();
        if primary_button(ui, "Rotate", ready) {
            if let Some(out) = pdf_dialog().set_file_name("Rotated.pdf").save_file() {
                let parts: Vec<(u32, u32, i64)> =
                    self.parts.iter().map(|p| (p.start, p.end, p.turns)).collect();
                let input = &self.file.as_ref().unwrap().path;
                run(status, "File pages rotated successfully", pdf::rotate(input, &parts, &out));
            }
        }
    }
}

// ---------- reorder ----------

#[derive(Default)]
pub struct Reorder {
    recto: Option<Picked>,
    verso: Option<Picked>,
}

impl Reorder {
    pub fn ui(&mut self, ui: &mut Ui, status: &mut Status) {
        ui.label("Reorder the pages of a recto-verso PDF document after scanning:");
        ui.weak("• Recto scan: scan with the auto feeder → odd pages (1, 3, 5, …)");
        ui.weak("• Verso scan: scan the stack as it comes out → even pages in reverse order (10, 8, 6, …)");
        ui.add_space(6.0);
        file_card(ui, "Recto file (odd pages)", &mut self.recto, status);
        ui.add_space(6.0);
        file_card(ui, "Verso file (even pages, reverse order)", &mut self.verso, status);
        ui.add_space(8.0);
        let ready = self.recto.is_some() && self.verso.is_some();
        if primary_button(ui, "Reorder", ready) {
            let (recto, verso) = (&self.recto.as_ref().unwrap().path, &self.verso.as_ref().unwrap().path);
            let name = format!("{}_reordered.pdf", stem(recto));
            if let Some(out) = pdf_dialog().set_file_name(name).save_file() {
                run(status, "File reordered successfully", pdf::reorder(recto, verso, &out));
            }
        }
    }
}

// ---------- about ----------

pub fn about(ui: &mut Ui) {
    ui.vertical_centered(|ui| {
        ui.add_space(40.0);
        ui.label(RichText::new("PDF Chopper").heading().strong().color(ACCENT));
        ui.weak(format!("version {}", env!("CARGO_PKG_VERSION")));
        ui.add_space(20.0);
        ui.label("Developed by Tenera IT using:");
        ui.label("• Rust + egui");
        ui.label("• lopdf");
        ui.add_space(10.0);
        ui.label("Released \"as is\" and free to use.");
    });
}
