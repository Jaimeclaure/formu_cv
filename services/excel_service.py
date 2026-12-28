"""Servicio de análisis estructural y escritura preservando estilos en Excel (.xlsx).

Opera directamente sobre el libro cargado con ``openpyxl`` en memoria para
conservar estrictamente estilos, fuentes, bordes, colores, celdas combinadas,
imágenes, anchos de columna, altos de fila y fórmulas originales.
"""

from __future__ import annotations

import io
from dataclasses import dataclass, field
from typing import Any

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter


@dataclass
class SheetStructure:
    """Resumen estructural de una hoja de Excel para enviar al modelo."""

    name: str
    max_row: int
    max_col: int
    empty_fillable_coords: list[str]
    merged_anchor_map: dict[str, str]
    merged_span_map: dict[str, str]
    prompt_representation: str


@dataclass
class WorkbookStructure:
    """Estructura completa de un libro Excel."""

    sheets: list[SheetStructure]
    total_fillable_cells: int

    def to_prompt_text(self) -> str:
        """Genera una representación textual compacta y precisa del formulario."""
        blocks: list[str] = []
        for sheet in self.sheets:
            blocks.append(
                f"### HOJA: \"{sheet.name}\" (Filas: {sheet.max_row}, Celdas vacías rellenables: {len(sheet.empty_fillable_coords)})\n"
                f"{sheet.prompt_representation}"
            )
        return "\n\n".join(blocks)


@dataclass
class AppliedCellChange:
    """Registro de una celda escrita exitosamente."""

    sheet: str
    cell: str
    value: str
    merged_span: str = ""


@dataclass
class SkippedCellChange:
    """Registro de una propuesta de escritura omitida por seguridad."""

    sheet: str
    cell: str
    value: str
    reason: str


@dataclass
class ExcelWriteResult:
    """Resultado de aplicar los valores al archivo Excel original."""

    output_bytes: bytes
    applied: list[AppliedCellChange] = field(default_factory=list)
    skipped: list[SkippedCellChange] = field(default_factory=list)


def _has_visible_border(cell: Any) -> bool:
    border = getattr(cell, "border", None)
    if not border:
        return False
    return any(
        getattr(side, "style", None) is not None
        for side in (border.left, border.right, border.top, border.bottom)
    )


def _has_visible_fill(cell: Any) -> bool:
    fill = getattr(cell, "fill", None)
    if not fill:
        return False
    return getattr(fill, "fill_type", None) not in (None, "none")


def _clean_cell_display(value: Any) -> str:
    text = str(value).replace("\r\n", "\n").replace("\r", "\n").strip()
    return " / ".join(line.strip() for line in text.splitlines() if line.strip())


def _build_merged_maps(ws: Any) -> tuple[dict[str, str], dict[str, str]]:
    """Construye mapas de celdas combinadas:
    - ``anchor_map``: cualquier coordenada dentro de un rango combinado -> celda ancla superior izquierda.
    - ``span_map``: celda ancla -> rango completo (ej. ``D6 -> D6:E6``).
    """
    anchor_map: dict[str, str] = {}
    span_map: dict[str, str] = {}

    for merged_range in ws.merged_cells.ranges:
        anchor_coord = f"{get_column_letter(merged_range.min_col)}{merged_range.min_row}"
        span_str = str(merged_range)
        span_map[anchor_coord] = span_str
        for row_idx in range(merged_range.min_row, merged_range.max_row + 1):
            for col_idx in range(merged_range.min_col, merged_range.max_col + 1):
                coord = f"{get_column_letter(col_idx)}{row_idx}"
                anchor_map[coord] = anchor_coord

    return anchor_map, span_map


def analyze_excel_structure(excel_bytes: bytes) -> WorkbookStructure:
    """Analiza todas las hojas del Excel y extrae etiquetas y casillas vacías rellenables."""
    if not excel_bytes:
        raise ValueError("El archivo Excel está vacío.")

    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=False)
    sheet_structures: list[SheetStructure] = []
    total_fillable = 0

    for ws in wb.worksheets:
        anchor_map, span_map = _build_merged_maps(ws)

        # Determinar límites activos reales (incluyendo celdas con valor, borde o combinación)
        active_min_col = ws.max_column
        active_max_col = 1
        active_max_row = 1
        has_any_content = False

        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(row=r, column=c)
                if isinstance(cell, MergedCell):
                    continue
                val = cell.value
                coord = cell.coordinate
                is_active = (
                    (val is not None and str(val).strip() != "")
                    or coord in span_map
                    or _has_visible_border(cell)
                )
                if is_active:
                    has_any_content = True
                    active_min_col = min(active_min_col, c)
                    active_max_col = max(active_max_col, c)
                    active_max_row = max(active_max_row, r)

        if not has_any_content:
            sheet_structures.append(
                SheetStructure(
                    name=ws.title,
                    max_row=ws.max_row,
                    max_col=ws.max_column,
                    empty_fillable_coords=[],
                    merged_anchor_map=anchor_map,
                    merged_span_map=span_map,
                    prompt_representation="(Hoja vacía)",
                )
            )
            continue

        row_lines: list[str] = []
        empty_fillable: list[str] = []

        for r in range(1, active_max_row + 1):
            tokens: list[str] = []
            row_has_signal = False

            for c in range(active_min_col, active_max_col + 1):
                cell = ws.cell(row=r, column=c)
                if isinstance(cell, MergedCell):
                    continue

                coord = cell.coordinate
                span_suffix = f"[{span_map[coord]}]" if coord in span_map else ""
                val = cell.value

                if val is not None and str(val).strip() != "":
                    row_has_signal = True
                    val_str = _clean_cell_display(val)
                    if isinstance(val, str) and val.startswith("="):
                        tokens.append(f'{coord}{span_suffix}=<FÓRMULA: {val_str}>')
                    else:
                        tokens.append(f'{coord}{span_suffix}="{val_str}"')
                else:
                    # Celda vacía: incluirla como rellenable si tiene borde, combinación o está en una fila activa
                    is_styled_or_merged = (
                        coord in span_map
                        or _has_visible_border(cell)
                        or _has_visible_fill(cell)
                    )
                    if is_styled_or_merged:
                        row_has_signal = True
                        empty_fillable.append(coord)
                        tokens.append(f"{coord}{span_suffix}=[VACÍO]")

            if row_has_signal and tokens:
                row_lines.append(f"Fila {r}: " + " | ".join(tokens))

        total_fillable += len(empty_fillable)
        sheet_structures.append(
            SheetStructure(
                name=ws.title,
                max_row=active_max_row,
                max_col=active_max_col,
                empty_fillable_coords=empty_fillable,
                merged_anchor_map=anchor_map,
                merged_span_map=span_map,
                prompt_representation="\n".join(row_lines),
            )
        )

    wb.close()
    return WorkbookStructure(
        sheets=sheet_structures,
        total_fillable_cells=total_fillable,
    )


def apply_fills_to_excel(
    excel_bytes: bytes,
    fills: list[dict[str, str]],
) -> ExcelWriteResult:
    """Escribe los valores en el libro Excel original preservando estrictamente su formato.

    Reglas de seguridad:
    - Redirige automáticamente cualquier coordenada dentro de una celda combinada
      a su celda ancla superior izquierda.
    - Nunca sobrescribe celdas que ya contienen texto, etiquetas o fórmulas.
    - No modifica estilos, fuentes, bordes, colores, imágenes ni anchos de columna.
    """
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes))
    sheet_maps: dict[str, tuple[dict[str, str], dict[str, str]]] = {
        ws.title: _build_merged_maps(ws) for ws in wb.worksheets
    }

    applied: list[AppliedCellChange] = []
    skipped: list[SkippedCellChange] = []
    written_keys: set[tuple[str, str]] = set()

    for item in fills:
        sheet_name = (item.get("sheet") or "").strip()
        raw_coord = (item.get("cell") or "").strip().upper()
        value = (item.get("value") or "").strip()

        if not value:
            continue

        if sheet_name not in wb.sheetnames:
            # Si solo existe una hoja y el modelo dio un nombre ligeramente distinto, usar la única hoja
            if len(wb.sheetnames) == 1:
                sheet_name = wb.sheetnames[0]
            else:
                skipped.append(
                    SkippedCellChange(
                        sheet=sheet_name or "(desconocida)",
                        cell=raw_coord,
                        value=value,
                        reason="La hoja indicada no existe en el archivo Excel.",
                    )
                )
                continue

        ws = wb[sheet_name]
        anchor_map, span_map = sheet_maps[sheet_name]
        target_coord = anchor_map.get(raw_coord, raw_coord)

        if (sheet_name, target_coord) in written_keys:
            skipped.append(
                SkippedCellChange(
                    sheet=sheet_name,
                    cell=target_coord,
                    value=value,
                    reason="Celda ya rellenada previamente en este proceso.",
                )
            )
            continue

        try:
            cell = ws[target_coord]
        except Exception:
            skipped.append(
                SkippedCellChange(
                    sheet=sheet_name,
                    cell=raw_coord,
                    value=value,
                    reason="Coordenada de celda inválida.",
                )
            )
            continue

        if isinstance(cell, MergedCell):
            skipped.append(
                SkippedCellChange(
                    sheet=sheet_name,
                    cell=target_coord,
                    value=value,
                    reason="Celda combinada secundaria (solo lectura).",
                )
            )
            continue

        if cell.value is not None and str(cell.value).strip() != "":
            skipped.append(
                SkippedCellChange(
                    sheet=sheet_name,
                    cell=target_coord,
                    value=value,
                    reason=f"Celda protegida porque ya contenía: '{_clean_cell_display(cell.value)[:40]}'",
                )
            )
            continue

        # Escribir valor directamente en la celda preservando todos sus atributos de estilo
        cell.value = value
        written_keys.add((sheet_name, target_coord))
        applied.append(
            AppliedCellChange(
                sheet=sheet_name,
                cell=target_coord,
                value=value,
                merged_span=span_map.get(target_coord, ""),
            )
        )

    out_buffer = io.BytesIO()
    wb.save(out_buffer)
    wb.close()
    out_buffer.seek(0)

    return ExcelWriteResult(
        output_bytes=out_buffer.getvalue(),
        applied=applied,
        skipped=skipped,
    )


def build_sheet_preview_rows(excel_bytes: bytes, sheet_name: str, max_rows: int = 160) -> list[list[str]]:
    """Genera una vista previa tabular en texto de una hoja del Excel resultante."""
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=False)
    if sheet_name not in wb.sheetnames:
        wb.close()
        return []

    ws = wb[sheet_name]
    rows: list[list[str]] = []
    limit_row = min(ws.max_row, max_rows)

    for r in range(1, limit_row + 1):
        row_vals = [
            "" if ws.cell(row=r, column=c).value is None else str(ws.cell(row=r, column=c).value)
            for c in range(1, ws.max_column + 1)
        ]
        if any(v.strip() for v in row_vals):
            rows.append([str(r)] + row_vals)

    wb.close()
    return rows
