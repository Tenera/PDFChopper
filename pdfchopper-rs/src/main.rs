// Never open a console window (also for `cargo run`); ignored on non-Windows targets.
#![windows_subsystem = "windows"]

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
    merge: tabs::FileList,
    split: tabs::Split,
    rotate: tabs::Rotate,
    interleave: tabs::FileList,
    reorder: tabs::Reorder,
    logo: Option<egui::TextureHandle>,
}

/// Quicksand Medium everywhere (Avalonia/SukiUI look); egui's default fonts stay as fallback for symbols.
fn fonts(ctx: &egui::Context) {
    use egui::{FontData, FontDefinitions, FontFamily};
    use std::sync::Arc;
    let mut f = FontDefinitions::default();
    f.font_data.insert(
        "quicksand".into(),
        Arc::new(FontData::from_static(include_bytes!("../assets/fonts/Quicksand-Medium.ttf"))),
    );
    f.font_data.insert(
        "quicksand-bold".into(),
        Arc::new(FontData::from_static(include_bytes!("../assets/fonts/Quicksand-Bold.ttf"))),
    );
    let fallback = f.families[&FontFamily::Proportional].clone();
    let with = |first: &str| {
        let mut v = vec![first.to_owned()];
        v.extend(fallback.iter().cloned());
        v
    };
    f.families.insert(FontFamily::Proportional, with("quicksand"));
    f.families.insert(FontFamily::Name("bold".into()), with("quicksand-bold"));
    ctx.set_fonts(f);
}

/// Bold text (egui's `.strong()` only changes the color).
pub fn bold(text: impl Into<String>) -> RichText {
    RichText::new(text).family(egui::FontFamily::Name("bold".into()))
}

fn style(ctx: &egui::Context) {
    fonts(ctx);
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
    // Thin borders on buttons and text boxes so they stand out on the light panel.
    ctx.style_mut_of(egui::Theme::Light, |s| {
        s.visuals.extreme_bg_color = Color32::WHITE;
        s.visuals.widgets.inactive.bg_stroke = egui::Stroke::new(1.0, Color32::from_gray(205));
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
            ui.horizontal(|ui| {
                ui.label(RichText::new(format!("{icon}{}", self.status.msg)).color(color));
                ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                    ui.weak(format!(
                        "PDF Chopper v{} · built {} · Tenera IT",
                        env!("CARGO_PKG_VERSION"),
                        env!("BUILD_DATE"),
                    ));
                });
            });
            ui.add_space(2.0);
        });

        // Less room under the content than egui's default, so the action button sits close to the footer.
        let frame = egui::Frame::central_panel(ui.style()).inner_margin(egui::Margin {
            left: 8,
            right: 8,
            top: 8,
            bottom: 6,
        });
        egui::CentralPanel::default().frame(frame).show(ui, |ui| {
            ui.horizontal(|ui| {
                ui.spacing_mut().item_spacing.x = 20.0;
                for (t, name) in TABS {
                    let selected = self.tab == t;
                    let text = bold(name).size(15.0);
                    let text = if selected { text.color(ACCENT) } else { text };
                    let r = ui.add(egui::Label::new(text).sense(egui::Sense::click()));
                    if selected {
                        let y = r.rect.bottom() + 3.0;
                        ui.painter().line_segment(
                            [egui::pos2(r.rect.left(), y), egui::pos2(r.rect.right(), y)],
                            egui::Stroke::new(2.5, ACCENT),
                        );
                    }
                    if r.on_hover_cursor(egui::CursorIcon::PointingHand).clicked() {
                        self.tab = t;
                    }
                }
                ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                    let dark = ui.visuals().dark_mode;
                    let btn = ui.button(if dark { "☀" } else { "🌙" });
                    if btn.on_hover_text("Toggle theme").clicked() {
                        ui.ctx().set_theme(if dark { egui::Theme::Light } else { egui::Theme::Dark });
                    }
                });
            });
            ui.add_space(10.0);
            match self.tab {
                Tab::Merge => self.merge.ui(ui, &mut self.status, &tabs::MERGE),
                Tab::Split => self.split.ui(ui, &mut self.status),
                Tab::Rotate => self.rotate.ui(ui, &mut self.status),
                Tab::Interleave => self.interleave.ui(ui, &mut self.status, &tabs::INTERLEAVE),
                Tab::Reorder => self.reorder.ui(ui, &mut self.status),
                Tab::About => tabs::about(ui, &mut self.logo),
            }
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
    // Release builds abort on panic and have no console: tell the user instead of vanishing silently.
    let previous = std::panic::take_hook();
    std::panic::set_hook(Box::new(move |info| {
        previous(info);
        rfd::MessageDialog::new()
            .set_level(rfd::MessageLevel::Error)
            .set_title("PDF Chopper stopped unexpectedly")
            .set_description(info.to_string())
            .show();
    }));
    eframe::run_native(
        "PDF Chopper",
        eframe::NativeOptions {
            viewport: egui::ViewportBuilder::default()
                .with_inner_size([960.0, 560.0])
                .with_min_inner_size([720.0, 480.0])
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
                logo: None,
            }))
        }),
    )
}
