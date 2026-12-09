use std::path::{PathBuf, Path};
use calamine::{Data, Range, Reader, Xlsx, XlsxError, open_workbook};


pub(crate) fn pick_xlsx_file() -> Option<PathBuf> {

    rfd::FileDialog::new()
        .set_title("Wybierz plik z macierzą korelacji")
            .add_filter("Excel", &["xlsx"])
                .pick_file()

}

pub(crate) fn load_xlsx(path: &Path) -> Result<Range<Data>, XlsxError> {

    let mut workbook: Xlsx<_> = open_workbook(path)?;

    match workbook.worksheet_range_at(0) {
        Some(result) => result,
        None => Err(XlsxError::WorksheetNotFound("Pierwszy arkusz".into())),
    }
}