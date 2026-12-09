mod read_load_save;


use calamine::{Range, Data};
use eframe::egui;
use egui_extras::{Column, TableBuilder};


fn main() -> eframe::Result {

    let app_name = "Metoda Hellwiga";

    let options = eframe::NativeOptions {
        viewport: egui::ViewportBuilder::default().with_drag_and_drop(true),
        ..Default::default()
    };


    let mut selected_file = None;
    let mut sheet: Option<Range<Data>> = None;
    let mut selected_row: Option<usize> = None;
    let mut status = String::from("Przeciągnij plik na okno aplikacji lub wybierz go z Eksploratora Plików");

    eframe::run_ui_native(
        app_name,
        options,
        

        move |ui, _frame| {
            // Drag&Drop
            let dropped_path = ui.input(|input| {
            input.raw.dropped_files.first().map(|file| file.path().to_path_buf())
            });

            if let Some(path) = dropped_path {
                if path.extension().is_some_and(|ext| ext.eq_ignore_ascii_case("xlsx")) {
                    status = format!("Wybrany Plik: {}", path.display());
                    selected_file = Some(path);
                } else {
                    status = String::from("Upuść plik .xlsx");
                }
            }



            egui::Panel::bottom("status_bar")
                .resizable(false)
                .show(ui, |ui| {
                    ui.label(status.as_str());
                });

            egui::CentralPanel::default().show(ui, |ui| {
                if ui.button("Wybierz plik Excel").clicked() {
                    match read_load_save::pick_xlsx_file() {
                        Some(path) => {
                            status = format!("Wybrany Plik: {}", path.display());
                            selected_file = Some(path);
                        }
                        None => {
                            status = String::from("Anulowano wybór");
                        }
                    }

                    ui.ctx().request_repaint();
                }
            });
        },
    )
}


