import os
from pathlib import Path

import win32com.client  # type: ignore


def ensure_output_path(output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    return output_path


def _save_as_pdf_via_com(com_app, input_path: Path, output_path: Path, close_obj=True) -> Path:
    """
    Utilidad genérica para guardar un archivo de Office como PDF usando COM.
    """
    pdf_path = ensure_output_path(output_path.with_suffix(".pdf"))
    doc = None
    try:
        doc = com_app.Open(str(input_path))
        # 17 = wdExportFormatPDF / ppSaveAsPDF / xlTypePDF según aplicación
        doc.SaveAs(str(pdf_path), FileFormat=17)
    finally:
        if doc is not None and close_obj:
            doc.Close()
    return pdf_path


def word_to_pdf(input_file: str, output_file: str | None = None) -> str:
    """
    Convierte un Word (.doc o .docx) a PDF usando Microsoft Word.
    """
    input_path = Path(input_file).resolve()
    if output_file:
        output_path = Path(output_file).resolve()
    else:
        output_path = input_path.with_suffix(".pdf")

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    try:
        pdf_path = _save_as_pdf_via_com(word.Documents, input_path, output_path)
    finally:
        word.Quit()
    return str(pdf_path)


def excel_to_pdf(input_file: str, output_file: str | None = None) -> str:
    """
    Convierte un Excel (.xls, .xlsx) a PDF usando Microsoft Excel.
    """
    input_path = Path(input_file).resolve()
    if output_file:
        output_path = Path(output_file).resolve()
    else:
        output_path = input_path.with_suffix(".pdf")

    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    wb = None
    try:
        wb = excel.Workbooks.Open(str(input_path))
        pdf_path = ensure_output_path(output_path.with_suffix(".pdf"))
        # ExportAsFixedFormat: 0 = xlTypePDF
        wb.ExportAsFixedFormat(0, str(pdf_path))
    finally:
        if wb is not None:
            wb.Close(False)
        excel.Quit()
    return str(pdf_path)


def ppt_to_pdf(input_file: str, output_file: str | None = None) -> str:
    """
    Convierte un PowerPoint (.ppt, .pptx) a PDF usando Microsoft PowerPoint.
    """
    input_path = Path(input_file).resolve()
    if output_file:
        output_path = Path(output_file).resolve()
    else:
        output_path = input_path.with_suffix(".pdf")

    ppt_app = win32com.client.Dispatch("PowerPoint.Application")
    ppt_app.Visible = True
    presentation = None
    try:
        presentation = ppt_app.Presentations.Open(str(input_path), WithWindow=False)
        pdf_path = ensure_output_path(output_path.with_suffix(".pdf"))
        # 32 = ppSaveAsPDF
        presentation.SaveAs(str(pdf_path), 32)
    finally:
        if presentation is not None:
            presentation.Close()
        ppt_app.Quit()
    return str(pdf_path)


__all__ = ["word_to_pdf", "excel_to_pdf", "ppt_to_pdf"]

