"""Servicio de extracción fiel de texto y tablas desde archivos PDF.

Utiliza ``pdfplumber`` (ya instalado en el entorno) como motor principal para
preservar la disposición del texto y capturar tablas estructuradas, con
respaldo automático en ``pypdf``.
"""

from __future__ import annotations

import io
from dataclasses import dataclass, field


@dataclass
class PDFExtractionResult:
    """Resultado estructurado de la extracción de contenido de un PDF."""

    text: str
    page_count: int
    char_count: int
    tables_found: int
    extractor: str
    warnings: list[str] = field(default_factory=list)


def _format_table_markdown(table: list[list[str | None]]) -> str:
    """Convierte una tabla extraída por pdfplumber a formato Markdown limpio."""
    cleaned_rows: list[list[str]] = []
    for row in table:
        if not row:
            continue
        cleaned = [" ".join((cell or "").split()) for cell in row]
        if any(cleaned):
            cleaned_rows.append(cleaned)

    if not cleaned_rows:
        return ""

    col_count = max(len(r) for r in cleaned_rows)
    padded = [r + [""] * (col_count - len(r)) for r in cleaned_rows]

    lines = [
        "| " + " | ".join(padded[0]) + " |",
        "| " + " | ".join(["---"] * col_count) + " |",
    ]
    for row in padded[1:]:
        lines.append("| " + " | ".join(row) + " |")
    return "\n".join(lines)


def _extract_with_pdfplumber(pdf_bytes: bytes) -> PDFExtractionResult:
    import pdfplumber

    pages_output: list[str] = []
    total_tables = 0
    warnings: list[str] = []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        page_count = len(pdf.pages)
        for idx, page in enumerate(pdf.pages, start=1):
            page_sections: list[str] = [f"=== PÁGINA {idx} ==="]

            raw_text = page.extract_text(x_tolerance=2, y_tolerance=3) or ""
            cleaned_lines = [line.rstrip() for line in raw_text.splitlines() if line.strip()]
            if cleaned_lines:
                page_sections.append("\n".join(cleaned_lines))

            tables = page.extract_tables() or []
            for t_idx, table in enumerate(tables, start=1):
                md_table = _format_table_markdown(table)
                if md_table:
                    total_tables += 1
                    page_sections.append(f"\n[Tabla {idx}.{t_idx}]\n{md_table}")

            pages_output.append("\n".join(page_sections))

    full_text = "\n\n".join(pages_output).strip()
    if len(full_text) < 40:
        warnings.append(
            "Se extrajo muy poco texto del PDF. Verifica que no sea un documento escaneado como imagen sin OCR."
        )

    return PDFExtractionResult(
        text=full_text,
        page_count=page_count,
        char_count=len(full_text),
        tables_found=total_tables,
        extractor="pdfplumber",
        warnings=warnings,
    )


def _extract_with_pypdf(pdf_bytes: bytes) -> PDFExtractionResult:
    from pypdf import PdfReader

    reader = PdfReader(io.BytesIO(pdf_bytes))
    pages_output: list[str] = []
    warnings: list[str] = []

    for idx, page in enumerate(reader.pages, start=1):
        raw_text = page.extract_text() or ""
        cleaned_lines = [line.rstrip() for line in raw_text.splitlines() if line.strip()]
        pages_output.append(f"=== PÁGINA {idx} ===\n" + "\n".join(cleaned_lines))

    full_text = "\n\n".join(pages_output).strip()
    if len(full_text) < 40:
        warnings.append(
            "Se extrajo muy poco texto del PDF. Verifica que no sea un documento escaneado como imagen sin OCR."
        )

    return PDFExtractionResult(
        text=full_text,
        page_count=len(reader.pages),
        char_count=len(full_text),
        tables_found=0,
        extractor="pypdf",
        warnings=warnings,
    )


def extract_pdf_content(pdf_bytes: bytes) -> PDFExtractionResult:
    """Extrae texto y tablas de un PDF en memoria.

    Intenta primero con ``pdfplumber`` y recurre a ``pypdf`` si ocurre un error
    inesperado al abrir o analizar el archivo.
    """
    if not pdf_bytes:
        raise ValueError("El archivo PDF está vacío.")

    try:
        return _extract_with_pdfplumber(pdf_bytes)
    except Exception as primary_err:
        try:
            result = _extract_with_pypdf(pdf_bytes)
            result.warnings.append(
                f"Se utilizó el extractor de respaldo (pypdf) debido a un aviso en pdfplumber: {primary_err}"
            )
            return result
        except Exception as fallback_err:
            raise RuntimeError(
                f"No se pudo leer el archivo PDF. Error principal: {primary_err} | Respaldo: {fallback_err}"
            ) from fallback_err
