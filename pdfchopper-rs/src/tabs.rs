use crate::pdf::{self, Source};
use crate::{ACCENT, Status, bold};
use eframe::egui::{self, Align, Align2, Button, ComboBox, DragValue, FontId, Layout, Sense, TextEdit, Ui, vec2};
use std::error::Error;
use std::path::{Path, PathBuf};

// shortcut: file dialogs and PDF work run on the UI thread, so huge files freeze the window
// briefly; move to a worker thread if that becomes noticeable.

const BTN_W: f32 = 140.0;
// Every row is exactly this tall, at least as tall as the biggest widget (DragValue ~31px); a taller
// widget would grow its cell and push the next cell down.
const ROW_H: f32 = 32.0;
const NUM_W: f32 = 80.0;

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

fn run(status: &mut Status, ok: &str, r: Result<pdf::Warnings, Box<dyn Error>>) {
    match r {
        Ok(w) if w.is_empty() => status.ok(ok),
        Ok(w) => {
            let more = if w.len() > 1 { format!(" (+{} more)", w.len() - 1) } else { String::new() };
            status.warn(format!("{ok}, but: {}{more}", w[0]));
        }
        Err(e) => status.err(format!("Error: {e}")),
    }
}

// ---------- building blocks ----------

/// Action button, bottom-left of a tab (like the Avalonia version).
fn primary_button(ui: &mut Ui, text: &str, enabled: bool) -> bool {
    let b = Button::new(bold(text).color(egui::Color32::WHITE)).fill(ACCENT);
    ui.add_enabled(enabled, |ui: &mut Ui| ui.add_sized([BTN_W, 32.0], b)).clicked()
}

fn side_button(ui: &mut Ui, text: &str, enabled: bool) -> bool {
    ui.add_enabled(enabled, |ui: &mut Ui| ui.add_sized([BTN_W, 30.0], Button::new(text))).clicked()
}

/// A fixed-height row; children are centered in it. (egui's `horizontal` grows with the tallest
/// widget so far, which puts later widgets a few pixels lower.)
fn row<R>(ui: &mut Ui, add: impl FnOnce(&mut Ui) -> R) -> R {
    ui.allocate_ui_with_layout(
        vec2(ui.available_width(), ROW_H),
        Layout::left_to_right(Align::Center),
        |ui| {
            ui.set_min_height(ROW_H);
            add(ui)
        },
    )
    .inner
}

/// A fixed-width, vertically centered cell.
fn cell<R>(ui: &mut Ui, w: f32, add: impl FnOnce(&mut Ui) -> R) -> R {
    ui.allocate_ui_with_layout(vec2(w, ROW_H), Layout::left_to_right(Align::Center), |ui| {
        ui.set_min_size(vec2(w, ROW_H));
        add(ui)
    })
    .inner
}

fn header(ui: &mut Ui, w: f32, text: &str) {
    cell(ui, w, |ui| ui.label(bold(text)));
}

/// Selectable, left-aligned, clipped text row. Returns true when clicked.
fn row_label(ui: &mut Ui, w: f32, selected: bool, text: &str) -> bool {
    let (rect, resp) = ui.allocate_exact_size(vec2(w, ROW_H), Sense::click());
    let radius = egui::CornerRadius::same(4);
    if selected {
        ui.painter().rect_filled(rect, radius, ui.visuals().selection.bg_fill);
    } else if resp.hovered() {
        ui.painter().rect_filled(rect, radius, ui.visuals().widgets.hovered.weak_bg_fill);
    }
    let color = if selected { egui::Color32::WHITE } else { ui.visuals().text_color() };
    ui.painter().with_clip_rect(rect).text(
        rect.left_center() + vec2(6.0, 0.0),
        Align2::LEFT_CENTER,
        text,
        FontId::proportional(15.0),
        color,
    );
    resp.clicked()
}

fn card(ui: &mut Ui, title: &str, add: impl FnOnce(&mut Ui)) {
    egui::Frame::group(ui.style())
        .corner_radius(8)
        .inner_margin(10)
        .show(ui, |ui| {
            ui.set_width(ui.available_width());
            ui.label(bold(title));
            add(ui);
        });
}

/// Bordered table area on the left, 140px button column on the right; fills the tab height
/// minus room for the action button. Both parts get the state as a parameter, so they can
/// both mutate it.
fn list_layout<S>(
    ui: &mut Ui,
    state: &mut S,
    table: impl FnOnce(&mut Ui, &mut S),
    buttons: impl FnOnce(&mut Ui, &mut S),
) {
    let h = (ui.available_height() - 42.0).max(140.0);
    ui.horizontal_top(|ui| {
        let w = (ui.available_width() - BTN_W - ui.spacing().item_spacing.x).max(240.0);
        ui.allocate_ui_with_layout(vec2(w, h), Layout::top_down(Align::Min), |ui| {
            egui::Frame::new()
                .stroke(ui.visuals().widgets.noninteractive.bg_stroke)
                .corner_radius(6)
                .inner_margin(6)
                .show(ui, |ui| {
                    ui.set_width(ui.available_width());
                    ui.set_min_height(h - 14.0);
                    table(ui, state);
                });
        });
        ui.vertical(|ui| {
            ui.set_width(BTN_W);
            buttons(ui, state);
        });
    });
}

/// Move the selected item one step (-1 = up, +1 = down); the selection follows it.
fn move_selected<T>(items: &mut [T], sel: &mut Option<usize>, delta: isize) {
    let Some(i) = sel.filter(|&i| i < items.len()) else { return };
    let j = i as isize + delta;
    if j < 0 || j as usize >= items.len() {
        return;
    }
    items.swap(i, j as usize);
    *sel = Some(j as usize);
}

fn delete_selected<T>(items: &mut Vec<T>, sel: &mut Option<usize>) {
    if let Some(i) = sel.filter(|&i| i < items.len()) {
        items.remove(i);
    }
    *sel = None;
}

/// Delete / Delete all (/ Up / Down) buttons for a list, in the Avalonia order.
fn list_buttons<T>(ui: &mut Ui, items: &mut Vec<T>, sel: &mut Option<usize>, reorderable: bool) {
    let i = sel.filter(|&i| i < items.len());
    if side_button(ui, "Delete", i.is_some()) {
        delete_selected(items, sel);
    }
    if side_button(ui, "Delete all", !items.is_empty()) {
        items.clear();
        *sel = None;
    }
    if reorderable {
        if side_button(ui, "Up", i.is_some_and(|i| i > 0)) {
            move_selected(items, sel, -1);
        }
        if side_button(ui, "Down", i.is_some_and(|i| i + 1 < items.len())) {
            move_selected(items, sel, 1);
        }
    }
}

// ---------- a picked file ----------

#[derive(Clone)]
pub struct Picked {
    path: PathBuf,
    pages: u32,
}

/// Path / Filename / # pages card with a "..." button. Returns true when a new file was picked.
fn file_card(ui: &mut Ui, title: &str, file: &mut Option<Picked>, status: &mut Status) -> bool {
    let mut changed = false;
    card(ui, title, |ui| {
        let path = file.as_ref().map_or(String::new(), |f| f.path.display().to_string());
        let name = file.as_ref().map_or(String::new(), |f| file_name(&f.path));
        let pages = file.as_ref().map_or(String::new(), |f| f.pages.to_string());
        row(ui, |ui| {
            cell(ui, 70.0, |ui| ui.label("Path:"));
            let w = (ui.available_width() - 40.0 - ui.spacing().item_spacing.x).max(100.0);
            ui.add_sized([w, 26.0], TextEdit::singleline(&mut path.as_str()));
            if ui.add_sized([40.0, 26.0], Button::new("...")).clicked() {
                if let Some(p) = pdf_dialog().pick_file() {
                    if let Some(pages) = page_count(&p, status) {
                        *file = Some(Picked { path: p, pages });
                        changed = true;
                    }
                }
            }
        });
        row(ui, |ui| {
            cell(ui, 70.0, |ui| ui.label("Filename:"));
            let w = (ui.available_width() - 150.0).max(100.0);
            ui.add_sized([w, 26.0], TextEdit::singleline(&mut name.as_str()));
            cell(ui, 60.0, |ui| ui.label("# pages:"));
            ui.add_sized([40.0, 26.0], TextEdit::singleline(&mut pages.as_str()));
        });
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
    cell(ui, NUM_W, |ui| ui.add(DragValue::new(start).range(1..=*end)));
    cell(ui, NUM_W, |ui| ui.add(DragValue::new(end).range(*start..=pages)));
}

/// Columns: Path | (Pages) | Start | End.
fn entry_table(ui: &mut Ui, items: &mut [Entry], sel: &mut Option<usize>, show_pages: bool) {
    let numeric = if show_pages { 3.0 } else { 2.0 };
    let sp = ui.spacing().item_spacing.x;
    let path_w = (ui.available_width() - numeric * (NUM_W + sp) - sp).max(100.0);
    row(ui, |ui| {
        header(ui, path_w, "Path");
        if show_pages {
            header(ui, NUM_W, "Pages");
        }
        header(ui, NUM_W, "Start");
        header(ui, NUM_W, "End");
    });
    ui.separator();
    egui::ScrollArea::vertical().auto_shrink([false, false]).show(ui, |ui| {
        for (i, e) in items.iter_mut().enumerate() {
            row(ui, |ui| {
                if row_label(ui, path_w, *sel == Some(i), &e.path.display().to_string()) {
                    *sel = Some(i);
                }
                if show_pages {
                    cell(ui, NUM_W, |ui| ui.label(e.pages.to_string()));
                }
                range_cells(ui, &mut e.start, &mut e.end, e.pages);
            });
        }
    });
}

// ---------- merge & interleave share a file list ----------

#[derive(Default)]
pub struct FileList {
    items: Vec<Entry>,
    sel: Option<usize>,
}

/// What differs between the Merge and Interleave tabs.
pub struct Mode {
    intro: &'static str,
    action: &'static str,
    default_name: &'static str,
    reorderable: bool,
    run: fn(&[Source], &Path) -> Result<pdf::Warnings, Box<dyn Error>>,
}

pub const MERGE: Mode =
    Mode { intro: "", action: "Merge", default_name: "Merged.pdf", reorderable: true, run: pdf::merge };

pub const INTERLEAVE: Mode = Mode {
    intro: "Interleave the pages of multiple PDF documents:",
    action: "Interleave",
    default_name: "Interleaved.pdf",
    reorderable: false,
    run: pdf::interleave,
};

impl FileList {
    pub fn ui(&mut self, ui: &mut Ui, status: &mut Status, mode: &Mode) {
        if !mode.intro.is_empty() {
            ui.label(mode.intro);
        }
        list_layout(
            ui,
            self,
            |ui, s| entry_table(ui, &mut s.items, &mut s.sel, true),
            |ui, s| {
                if side_button(ui, "Add", true) {
                    for p in pdf_dialog().pick_files().unwrap_or_default() {
                        if let Some(pages) = page_count(&p, status) {
                            s.items.push(Entry::new(p, pages));
                        }
                    }
                }
                list_buttons(ui, &mut s.items, &mut s.sel, mode.reorderable);
            },
        );
        if primary_button(ui, mode.action, self.items.len() > 1) {
            if let Some(out) = pdf_dialog().set_file_name(mode.default_name).save_file() {
                let sources: Vec<Source> = self
                    .items
                    .iter()
                    .map(|e| Source { path: &e.path, start: e.start, end: e.end })
                    .collect();
                run(status, &format!("{} completed successfully", mode.action), (mode.run)(&sources, &out));
            }
        }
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
        ui.label("Extracts:");
        list_layout(
            ui,
            self,
            |ui, s| entry_table(ui, &mut s.extracts, &mut s.sel, false),
            |ui, s| {
                if side_button(ui, "Add", s.file.is_some()) {
                    if let (Some(f), Some(out)) = (&s.file, pdf_dialog().set_file_name("Extract.pdf").save_file()) {
                        if pdf::same_file(&f.path, &out) {
                            status.warn("An extract cannot overwrite the file being split.");
                        } else if s.extracts.iter().any(|e| pdf::same_file(&e.path, &out)) {
                            status.warn("A file with the same path is already in the list of extracts.");
                        } else {
                            s.extracts.push(Entry::new(out, f.pages));
                        }
                    }
                }
                list_buttons(ui, &mut s.extracts, &mut s.sel, false);
            },
        );
        let ready = self.file.is_some() && !self.extracts.is_empty();
        if primary_button(ui, "Split", ready) {
            let input = &self.file.as_ref().unwrap().path;
            let extracts: Vec<Source> = self
                .extracts
                .iter()
                .map(|e| Source { path: &e.path, start: e.start, end: e.end })
                .collect();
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
        ui.label("Pages to rotate:");
        list_layout(
            ui,
            self,
            |ui, s| {
                let sp = ui.spacing().item_spacing.x;
                let part_w = (ui.available_width() - 3.5 * NUM_W - 4.0 * sp).max(60.0);
                row(ui, |ui| {
                    header(ui, part_w, "Part");
                    header(ui, NUM_W, "Start");
                    header(ui, NUM_W, "End");
                    header(ui, NUM_W * 1.5, "Rotation");
                });
                ui.separator();
                egui::ScrollArea::vertical().auto_shrink([false, false]).show(ui, |ui| {
                    for (i, p) in s.parts.iter_mut().enumerate() {
                        row(ui, |ui| {
                            if row_label(ui, part_w, s.sel == Some(i), &format!("Part {}", i + 1)) {
                                s.sel = Some(i);
                            }
                            range_cells(ui, &mut p.start, &mut p.end, p.pages);
                            cell(ui, NUM_W * 1.5, |ui| {
                                ComboBox::from_id_salt(("rot", i))
                                    .selected_text(format!("{}° clockwise", p.turns * 90))
                                    .width(NUM_W)
                                    .show_ui(ui, |ui| {
                                        for t in 0..4 {
                                            ui.selectable_value(&mut p.turns, t, format!("{}°", t * 90));
                                        }
                                    });
                            });
                        });
                    }
                });
            },
            |ui, s| {
                if side_button(ui, "Add", s.file.is_some()) {
                    let pages = s.file.as_ref().unwrap().pages;
                    s.parts.push(RotPart { pages, start: 1, end: pages, turns: 1 });
                }
                list_buttons(ui, &mut s.parts, &mut s.sel, false);
            },
        );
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
        ui.label("• Recto scan: scan the document with the auto feeder => odd pages (1, 3, 5, ...)");
        ui.label("• Verso scan: scan the document as it comes out after the first scan => even pages in reverse order (10, 8, 6, ...)");
        ui.label("Select both files and click the Reorder button to merge them in the correct order.");
        file_card(ui, "Recto file (odd pages)", &mut self.recto, status);
        file_card(ui, "Verso file (even pages, reverse order)", &mut self.verso, status);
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

pub fn about(ui: &mut Ui, logo: &mut Option<egui::TextureHandle>) {
    let tex = logo.get_or_insert_with(|| {
        let img = image::load_from_memory(include_bytes!("../assets/Logo.png"))
            .expect("embedded logo is valid")
            .into_rgba8();
        let size = [img.width() as usize, img.height() as usize];
        ui.ctx().load_texture(
            "logo",
            egui::ColorImage::from_rgba_unmultiplied(size, img.as_raw()),
            Default::default(),
        )
    });
    ui.vertical_centered(|ui| {
        ui.add_space(30.0);
        ui.add(egui::Image::new(&*tex).fit_to_exact_size(vec2(225.0, 101.0)));
        ui.add_space(20.0);
        ui.label("Developed by Tenera IT using:");
        ui.label("• Rust + egui");
        ui.label("• lopdf");
        ui.add_space(10.0);
        ui.label("Released \"as is\" and free to use.");
        ui.weak(format!("version {}", env!("CARGO_PKG_VERSION")));
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn move_selected_swaps_and_the_selection_follows() {
        let mut v = vec!['a', 'b', 'c'];
        let mut sel = Some(1);
        move_selected(&mut v, &mut sel, -1);
        assert_eq!((v.as_slice(), sel), (['b', 'a', 'c'].as_slice(), Some(0)));
        move_selected(&mut v, &mut sel, 1);
        move_selected(&mut v, &mut sel, 1);
        assert_eq!((v.as_slice(), sel), (['a', 'c', 'b'].as_slice(), Some(2)));
    }

    #[test]
    fn move_selected_stops_at_the_ends_and_ignores_no_or_stale_selection() {
        let mut v = vec![1, 2];
        let mut sel = Some(0);
        move_selected(&mut v, &mut sel, -1);
        assert_eq!((v.as_slice(), sel), ([1, 2].as_slice(), Some(0)));
        sel = Some(1);
        move_selected(&mut v, &mut sel, 1);
        assert_eq!((v.as_slice(), sel), ([1, 2].as_slice(), Some(1)));
        sel = None;
        move_selected(&mut v, &mut sel, 1);
        sel = Some(9); // stale index after the list shrank
        move_selected(&mut v, &mut sel, -1);
        assert_eq!(v, [1, 2]);
    }

    #[test]
    fn delete_selected_removes_the_item_and_clears_the_selection() {
        let mut v = vec!['a', 'b', 'c'];
        let mut sel = Some(1);
        delete_selected(&mut v, &mut sel);
        assert_eq!((v.as_slice(), sel), (['a', 'c'].as_slice(), None));
        sel = Some(7); // stale: nothing removed
        delete_selected(&mut v, &mut sel);
        assert_eq!((v.len(), sel), (2, None));
    }
}
