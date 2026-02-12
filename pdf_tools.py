from pathlib import Path
from typing import Iterable, List

from PyPDF2 import PdfReader, PdfWriter


def merge_pdfs(input_files: Iterable[str], output_file: str) -> str:
    """
    Une varios PDFs en un solo archivo.
    """
    writer = PdfWriter()

    for file in input_files:
        reader = PdfReader(file)
        for page in reader.pages:
            writer.add_page(page)

    output_path = Path(output_file).resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with open(output_path, "wb") as f_out:
        writer.write(f_out)

    return str(output_path)


def split_pdf(input_file: str, output_pattern: str) -> List[str]:
    """
    Corta un PDF en múltiples archivos, uno por página.

    - input_file: ruta al PDF original.
    - output_pattern: patrón de salida, por ejemplo 'salida/pagina_{num}.pdf'
      donde {num} será sustituido por el número de página (1-based).
    """
    input_path = Path(input_file).resolve()
    reader = PdfReader(str(input_path))
    generated_files: List[str] = []

    for idx, page in enumerate(reader.pages, start=1):
        writer = PdfWriter()
        writer.add_page(page)

        out_path = Path(output_pattern.format(num=idx)).resolve()
        out_path.parent.mkdir(parents=True, exist_ok=True)

        with open(out_path, "wb") as f_out:
            writer.write(f_out)

        generated_files.append(str(out_path))

    return generated_files


def split_pdf_range(
    input_file: str,
    start_page: int,
    end_page: int,
    output_file: str,
) -> str:
    """
    Corta un rango de páginas de un PDF y lo guarda como un solo archivo.

    - start_page y end_page son 1-based e inclusivos.
    """
    if start_page < 1 or end_page < 1:
        raise ValueError("Las páginas deben ser mayores o iguales a 1.")
    if end_page < start_page:
        raise ValueError("La página final no puede ser menor que la inicial.")

    input_path = Path(input_file).resolve()
    reader = PdfReader(str(input_path))
    total_pages = len(reader.pages)

    if start_page > total_pages:
        raise ValueError(
            f"La página inicial ({start_page}) es mayor que el número de páginas del PDF ({total_pages})."
        )

    # Limitar end_page al total de páginas
    end_page = min(end_page, total_pages)

    writer = PdfWriter()
    for page_num in range(start_page - 1, end_page):
        writer.add_page(reader.pages[page_num])

    output_path = Path(output_file).resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with open(output_path, "wb") as f_out:
        writer.write(f_out)

    return str(output_path)


__all__ = ["merge_pdfs", "split_pdf", "split_pdf_range"]

