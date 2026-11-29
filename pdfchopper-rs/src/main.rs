// No console window in release builds (debug builds keep it for panic output).
#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod pdf;
mod tabs;

use eframe::egui::{self, Color32, RichText};

pub const ACCENT: Color32 = Color32::from_rgb(37, 99, 235);

#[derive(Default)]
enum Level {
    #[default]
    Info,
    Ok,
    Warn,
    Err,
}

/// Result of the last action, shown in the bottom bar.
#[derive(Default)]
pub struct Status {
    level: Level,
    msg: String,
}

impl Status {
    pub fn ok(&mut self, m: impl Into<String>) {
        (self.level, self.msg) = (Level::Ok, m.into());
    }
    pub fn warn(&mut self, m: impl Into<String>) {
        (self.level, self.msg) = (Level::Warn, m.into());
    }
    pub fn err(&mut self, m: impl Into<String>) {
        (self.level, self.msg) = (Level::Err, m.into());
    }
}

#[derive(PartialEq, Clone, Copy)]
enum Tab {
    Merge,
    Split,
    Rotate,
    Interleave,
    Reorder,
    About,
}

const TABS: [(Tab, &str); 6] = [
    (Tab::Merge, "Merge"),
    (Tab::Split, "Split"),
    (Tab::Rotate, "Rotate"),
    (Tab::Interleave, "Interleave"),
    (Tab::Reorder, "Reorder"),
    (Tab::About, "About"),
];

struct App {
    tab: Tab,
    status: Status,
    merge: tabs::Merge,
    split: tabs::Split,
    rotate: tabs::Rotate,
    interleave: tabs::Interleave,
    reorder: tabs::Reorder,
}

fn style(ctx: &egui::Context) {
    use egui::{FontFamily::Proportional, FontId, TextStyle::*};
    ctx.all_styles_mut(|s| {
        s.text_styles.insert(Body, FontId::new(15.0, Proportional));
        s.text_styles.insert(Button, FontId::new(15.0, Proportional));
        s.text_styles.insert(Heading, FontId::new(26.0, Proportional));
        s.spacing.item_spacing = egui::vec2(8.0, 8.0);
        s.spacing.button_padding = egui::vec2(12.0, 6.0);
        s.spacing.interact_size.y = 28.0;
        let r = egui::CornerRadius::same(8);
        let w = &mut s.visuals.widgets;
        for v in [&mut w.noninteractive, &mut w.inactive, &mut w.hovered, &mut w.active, &mut w.open] {
            v.corner_radius = r;
        }
        s.visuals.selection.bg_fill = ACCENT;
        s.visuals.selection.stroke.color = Color32::WHITE;
        s.visuals.window_corner_radius = egui::CornerRadius::same(12);
    });
}

impl eframe::App for App {
    fn ui(&mut self, ui: &mut egui::Ui, _frame: &mut eframe::Frame) {
        egui::Panel::bottom("status").show(ui, |ui| {
            let (icon, color) = match self.status.level {
                Level::Info => ("", ui.visuals().weak_text_color()),
                Level::Ok => ("✔ ", Color32::from_rgb(22, 163, 74)),
                Level::Warn => ("⚠ ", Color32::from_rgb(217, 119, 6)),
                Level::Err => ("✖ ", Color32::from_rgb(220, 38, 38)),
            };
            ui.add_space(2.0);
            ui.label(RichText::new(format!("{icon}{}", self.status.msg)).color(color));
        });

        egui::CentralPanel::default().show(ui, |ui| {
            ui.horizontal(|ui| {
                ui.label(RichText::new("PDF Chopper").heading().strong().color(ACCENT));
                ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                    let dark = ui.visuals().dark_mode;
                    if ui.button(if dark { "Light" } else { "Dark" }).clicked() {
                        ui.ctx().set_theme(if dark { egui::Theme::Light } else { egui::Theme::Dark });
                    }
                });
            });
            ui.horizontal(|ui| {
                for (t, name) in TABS {
                    ui.selectable_value(&mut self.tab, t, RichText::new(name).size(15.0));
                }
            });
            ui.separator();
            egui::ScrollArea::vertical().auto_shrink([false, false]).show(ui, |ui| match self.tab {
                Tab::Merge => self.merge.ui(ui, &mut self.status),
                Tab::Split => self.split.ui(ui, &mut self.status),
                Tab::Rotate => self.rotate.ui(ui, &mut self.status),
                Tab::Interleave => self.interleave.ui(ui, &mut self.status),
                Tab::Reorder => self.reorder.ui(ui, &mut self.status),
                Tab::About => tabs::about(ui),
            });
        });
    }
}

fn window_icon() -> egui::IconData {
    let img = image::load_from_memory(include_bytes!("../assets/PDFChopper.ico"))
        .expect("embedded icon is valid")
        .into_rgba8();
    egui::IconData { width: img.width(), height: img.height(), rgba: img.into_raw() }
}

fn main() -> eframe::Result {
    eframe::run_native(
        "PDF Chopper",
        eframe::NativeOptions {
            viewport: egui::ViewportBuilder::default()
                .with_inner_size([760.0, 560.0])
                .with_min_inner_size([560.0, 420.0])
                .with_icon(window_icon()),
            ..Default::default()
        },
        Box::new(|cc| {
            style(&cc.egui_ctx);
            Ok(Box::new(App {
                tab: Tab::Merge,
                status: Status::default(),
                merge: Default::default(),
                split: Default::default(),
                rotate: Default::default(),
                interleave: Default::default(),
                reorder: Default::default(),
            }))
        }),
    )
}
