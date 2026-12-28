"""Servicio de análisis estructural y escritura preservando estilos en Excel (.xlsx).

Opera directamente sobre el libro cargado con ``openpyxl`` en memoria para
conservar estrictamente estilos, fuentes, bordes, colores, celdas combinadas,
imágenes, anchos de columna, altos de fila y fórmulas originales.
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from typing import Any

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter


NUMBERED_SECTION_RE = re.compile(r"^\s*(?:1|I)\s*[\.\)\-:]\s*\S+", re.IGNORECASE)
ANY_NUMBERED_SECTION_RE = re.compile(r"^\s*\d{1,2}\s*[\.\)\-:]\s*\S+")
INTERNAL_USE_RE = re.compile(
    r"(uso\s+interno|evaluaci[oó]n\s+interna|exclusivo\s+para\s+rrhh|solo\s+para\s+uso\s+interno|persona\s+que\s+realiz[oó]\s+la\s+preselecci[oó]n)",
    re.IGNORECASE,
)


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


def _build_merged_maps(
    ws: Any,
) -> tuple[dict[str, str], dict[str, str], dict[str, tuple[int, int, int, int]]]:
    """Construye mapas de celdas combinadas:
    - ``anchor_map``: cualquier coordenada dentro de un rango combinado -> celda ancla superior izquierda.
    - ``span_map``: celda ancla -> rango completo (ej. ``D6 -> D6:E6``).
    - ``bounds_map``: celda ancla -> ``(min_row, max_row, min_col, max_col)``.
    """
    anchor_map: dict[str, str] = {}
    span_map: dict[str, str] = {}
    bounds_map: dict[str, tuple[int, int, int, int]] = {}

    for merged_range in ws.merged_cells.ranges:
        anchor_coord = f"{get_column_letter(merged_range.min_col)}{merged_range.min_row}"
        span_str = str(merged_range)
        span_map[anchor_coord] = span_str
        bounds_map[anchor_coord] = (
            merged_range.min_row,
            merged_range.max_row,
            merged_range.min_col,
            merged_range.max_col,
        )
        for row_idx in range(merged_range.min_row, merged_range.max_row + 1):
            for col_idx in range(merged_range.min_col, merged_range.max_col + 1):
                coord = f"{get_column_letter(col_idx)}{row_idx}"
                anchor_map[coord] = anchor_coord

    return anchor_map, span_map, bounds_map


def _detect_vertical_blocks(
    ws: Any,
    bounds_map: dict[str, tuple[int, int, int, int]],
    span_map: dict[str, str],
) -> tuple[dict[int, str], list[dict[str, Any]]]:
    """Detecta bloques delimitados por celdas combinadas verticales con etiqueta
    (ej. ``B26:B29="DIPLOMADO"``, ``B30:B32="ESPECIALIDAD"``).

    Retorna:
    - ``row_to_block``: mapa ``row_idx -> etiqueta del bloque``.
    - ``blocks``: lista ordenada de metadatos de cada bloque vertical.
    """
    row_to_block: dict[int, str] = {}
    blocks: list[dict[str, Any]] = []

    for anchor_coord, (min_r, max_r, min_c, max_c) in sorted(
        bounds_map.items(), key=lambda kv: (kv[1][0], kv[1][2])
    ):
        if max_r <= min_r:
            continue
        val = ws[anchor_coord].value
        if val is None or str(val).strip() == "":
            continue
        label = _clean_cell_display(val)
        # Ignorar cuadros no tabulares como FOTOGRAFÍA o sellos en columnas derechas
        if label.upper() in {"FOTOGRAFÍA", "FOTOGRAFIA", "FOTO"} or "REV-" in label.upper():
            continue

        blocks.append(
            {
                "label": label,
                "span": span_map[anchor_coord],
                "min_row": min_r,
                "max_row": max_r,
                "min_col": min_c,
                "max_col": max_c,
                "fillable_rows": [],
            }
        )
        for r in range(min_r, max_r + 1):
            row_to_block[r] = label

    return row_to_block, blocks


def _detect_protected_rows(ws: Any, active_max_row: int) -> tuple[int, set[int], set[int]]:
    """Detecta automáticamente:
    1. ``first_form_row``: fila donde comienza la primera sección real del formulario.
       Todas las filas anteriores (cabecera institucional, logo, título, código Rev)
       quedan protegidas y excluidas de escritura.
    2. ``header_rows``: conjunto de filas de cabecera institucional (``1 .. first_form_row - 1``).
    3. ``internal_use_rows``: conjunto de filas pertenecientes a secciones de ``(uso interno)``.
    """
    first_form_row = 1
    search_limit = min(active_max_row, 25)

    # 1) Buscar la primera sección numerada (ej. "1. DATOS PERSONALES")
    for r in range(1, search_limit + 1):
        row_texts = [
            _clean_cell_display(ws.cell(row=r, column=c).value)
            for c in range(1, ws.max_column + 1)
            if ws.cell(row=r, column=c).value is not None
            and str(ws.cell(row=r, column=c).value).strip() != ""
        ]
        if any(NUMBERED_SECTION_RE.match(t) for t in row_texts):
            first_form_row = r
            break

    # 2) Respaldo: si no hay sección "1.", verificar si hay imágenes o códigos de revisión en las primeras filas
    if first_form_row == 1:
        max_img_row = 0
        for img in getattr(ws, "_images", []):
            anchor = getattr(img, "anchor", None)
            to_obj = getattr(anchor, "to", None)
            from_obj = getattr(anchor, "_from", None)
            if to_obj is not None and hasattr(to_obj, "row"):
                max_img_row = max(max_img_row, int(to_obj.row) + 1)
            elif from_obj is not None and hasattr(from_obj, "row"):
                max_img_row = max(max_img_row, int(from_obj.row) + 1)
        if 0 < max_img_row < active_max_row:
            first_form_row = max_img_row + 1

    header_rows = set(range(1, first_form_row))

    # 3) Detectar secciones marcadas como "(uso interno)" o equivalentes
    internal_use_rows: set[int] = set()
    in_internal_section = False
    for r in range(first_form_row, active_max_row + 1):
        row_texts = [
            _clean_cell_display(ws.cell(row=r, column=c).value)
            for c in range(1, ws.max_column + 1)
            if ws.cell(row=r, column=c).value is not None
            and str(ws.cell(row=r, column=c).value).strip() != ""
        ]
        joined = " ".join(row_texts)
        if INTERNAL_USE_RE.search(joined):
            in_internal_section = True
        elif in_internal_section and any(ANY_NUMBERED_SECTION_RE.match(t) for t in row_texts):
            # Si apareciera otra sección numerada no marcada como uso interno, salir
            in_internal_section = False

        if in_internal_section:
            internal_use_rows.add(r)

    return first_form_row, header_rows, internal_use_rows


def _format_header_summary(col_headers: dict[int, str]) -> str:
    """Agrupa columnas consecutivas con el mismo encabezado en una descripción legible.

    Ej.: ``Col B="Grado académico" | Col C:D="Título obtenido" | Col E="Año" | Col F:G="Universidad"``
    """
    if not col_headers:
        return ""

    sorted_cols = sorted(col_headers.keys())
    groups: list[tuple[int, int, str]] = []
    start_c = sorted_cols[0]
    prev_c = sorted_cols[0]
    curr_label = col_headers[start_c]

    for c in sorted_cols[1:]:
        lbl = col_headers[c]
        if c == prev_c + 1 and lbl == curr_label:
            prev_c = c
        else:
            groups.append((start_c, prev_c, curr_label))
            start_c = c
            prev_c = c
            curr_label = lbl
    groups.append((start_c, prev_c, curr_label))

    parts: list[str] = []
    for c1, c2, lbl in groups:
        col_ref = (
            f"Col {get_column_letter(c1)}"
            if c1 == c2
            else f"Col {get_column_letter(c1)}:{get_column_letter(c2)}"
        )
        parts.append(f'{col_ref}="{lbl}"')
    return " | ".join(parts)


def analyze_excel_structure(excel_bytes: bytes) -> WorkbookStructure:
    """Analiza todas las hojas del Excel y extrae etiquetas, encabezados de columna,
    bloques verticales, celdas combinadas multi-encabezado y casillas vacías rellenables.
    """
    if not excel_bytes:
        raise ValueError("El archivo Excel está vacío.")

    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=False)
    sheet_structures: list[SheetStructure] = []
    total_fillable = 0

    for ws in wb.worksheets:
        anchor_map, span_map, bounds_map = _build_merged_maps(ws)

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

        first_form_row, header_rows, internal_use_rows = _detect_protected_rows(ws, active_max_row)
        row_to_block, vertical_blocks = _detect_vertical_blocks(ws, bounds_map, span_map)
        block_by_label = {b["label"]: b for b in vertical_blocks}

        row_lines: list[str] = []
        empty_fillable: list[str] = []
        active_col_headers: dict[int, str] = {}
        active_col_span = max(1, active_max_col - active_min_col + 1)

        for r in range(1, active_max_row + 1):
            # Excluir completamente la cabecera institucional (logo, título, código Rev)
            if r in header_rows:
                continue

            # Excluir secciones de uso interno del conjunto de celdas editables
            if r in internal_use_rows:
                if r == min(internal_use_rows):
                    row_lines.append(
                        f"Filas {min(internal_use_rows)}-{max(internal_use_rows)}: "
                        "[SECCIÓN DE USO INTERNO — PROTEGIDA, NO RELLENAR]"
                    )
                continue
            # Primera pasada sobre la fila para detectar si es banner de sección o fila de encabezados
            non_empty_entries: list[tuple[int, int, str, str, bool]] = []
            empty_entries: list[tuple[int, int, str]] = []

            for c in range(active_min_col, active_max_col + 1):
                cell = ws.cell(row=r, column=c)
                if isinstance(cell, MergedCell):
                    continue

                coord = cell.coordinate
                if coord in bounds_map:
                    min_r_b, max_r_b, min_c_b, max_c_b = bounds_map[coord]
                    is_vertical_merge = max_r_b > min_r_b
                else:
                    min_c_b, max_c_b = c, c
                    is_vertical_merge = False

                val = cell.value
                if val is not None and str(val).strip() != "":
                    val_str = _clean_cell_display(val)
                    non_empty_entries.append((min_c_b, max_c_b, coord, val_str, is_vertical_merge))
                else:
                    is_styled_or_merged = (
                        coord in span_map
                        or _has_visible_border(cell)
                        or _has_visible_fill(cell)
                    )
                    if is_styled_or_merged:
                        empty_entries.append((min_c_b, max_c_b, coord))

            if not non_empty_entries and not empty_entries:
                continue

            # Detectar banner de sección (una sola celda que abarca la mayoría de columnas y sin vacíos)
            is_section_banner = False
            if len(non_empty_entries) == 1 and not empty_entries:
                c1, c2, _, _, _ = non_empty_entries[0]
                if (c2 - c1 + 1) >= max(2, active_col_span - 1):
                    is_section_banner = True
                    active_col_headers = {}

            # Detectar fila de encabezados de tabla:
            # - Al menos 2 celdas con texto y ninguna vacía en la fila (ej. filas 5, 19, 26, 30, 33, 36, 47, 55, 70, 78, 92, 101, 107)
            is_table_header_row = (
                not is_section_banner
                and len(non_empty_entries) >= 2
                and len(empty_entries) == 0
                and not any(val.startswith("=") for _, _, _, val, _ in non_empty_entries)
            )
            if is_table_header_row:
                new_headers: dict[int, str] = {}
                for c1, c2, _, val_str, is_vmerge in non_empty_entries:
                    # Las etiquetas de bloque vertical en columna izquierda (ej. DIPLOMADO) no son encabezados de columna rellenable
                    if is_vmerge:
                        continue
                    for col_i in range(c1, c2 + 1):
                        new_headers[col_i] = val_str
                if new_headers:
                    active_col_headers = new_headers

            # Registrar filas rellenables pertenecientes a bloques verticales
            block_label = row_to_block.get(r)
            if block_label and empty_entries and block_label in block_by_label:
                block_by_label[block_label]["fillable_rows"].append(r)

            # Construir tokens detallados de la fila
            tokens: list[str] = []
            for c in range(active_min_col, active_max_col + 1):
                cell = ws.cell(row=r, column=c)
                if isinstance(cell, MergedCell):
                    continue

                coord = cell.coordinate
                span_suffix = f"[{span_map[coord]}]" if coord in span_map else ""
                val = cell.value

                if val is not None and str(val).strip() != "":
                    val_str = _clean_cell_display(val)
                    if isinstance(val, str) and val.startswith("="):
                        tokens.append(f"{coord}{span_suffix}=<FÓRMULA: {val_str}>")
                    else:
                        tokens.append(f'{coord}{span_suffix}="{val_str}"')
                else:
                    is_styled_or_merged = (
                        coord in span_map
                        or _has_visible_border(cell)
                        or _has_visible_fill(cell)
                    )
                    if not is_styled_or_merged:
                        continue

                    empty_fillable.append(coord)

                    # Determinar encabezados cubiertos por esta celda vacía
                    if coord in bounds_map:
                        _, _, min_c_b, max_c_b = bounds_map[coord]
                    else:
                        min_c_b, max_c_b = c, c

                    covered_headers: list[str] = []
                    for col_i in range(min_c_b, max_c_b + 1):
                        hdr = active_col_headers.get(col_i)
                        if hdr and hdr not in covered_headers:
                            covered_headers.append(hdr)

                    if len(covered_headers) >= 2:
                        joined_hdrs = '" + "'.join(covered_headers)
                        tokens.append(
                            f'{coord}{span_suffix}=[VACÍO -> CELDA COMBINADA MULTI-ENCABEZADO: "{joined_hdrs}" -> CONCATENAR AMBOS VALORES]'
                        )
                    elif len(covered_headers) == 1:
                        tokens.append(
                            f'{coord}{span_suffix}=[VACÍO -> Col: "{covered_headers[0]}"]'
                        )
                    else:
                        tokens.append(f"{coord}{span_suffix}=[VACÍO]")

            if tokens:
                block_tag = (
                    f" [Bloque: {block_label} — SOLO {block_label}, PROHIBIDO otra categoría]"
                    if block_label
                    else ""
                )
                row_lines.append(f"Fila {r}{block_tag}: " + " | ".join(tokens))
                if is_table_header_row and active_col_headers:
                    row_lines.append(
                        f"  ↳ [ENCABEZADOS DE TABLA]: {_format_header_summary(active_col_headers)}"
                    )

        # Resumen de filas protegidas y bloques verticales al inicio de la hoja
        header_preamble: list[str] = []
        if header_rows:
            header_preamble.append(
                f"[CABECERA INSTITUCIONAL PROTEGIDA]: Filas 1-{first_form_row - 1} reservadas para logo/título/código (PROHIBIDO escribir aquí)."
            )
        if internal_use_rows:
            header_preamble.append(
                f"[USO INTERNO PROTEGIDO]: Filas {min(internal_use_rows)}-{max(internal_use_rows)} reservadas para evaluación interna (PROHIBIDO escribir aquí)."
            )
        valid_blocks = [b for b in vertical_blocks if b["fillable_rows"]]
        if valid_blocks:
            header_preamble.append(
                "[BLOQUES VERTICALES / CATEGORÍAS CON LÍMITE ESTRICTO DE FILAS]"
            )
            for b in valid_blocks:
                f_rows = b["fillable_rows"]
                row_range = (
                    f"fila {f_rows[0]}"
                    if len(f_rows) == 1
                    else f"filas {f_rows[0]}-{f_rows[-1]}"
                )
                header_preamble.append(
                    f'- "{b["label"]}" ({b["span"]}): {row_range} (máximo {len(f_rows)} registro(s); PROHIBIDO desbordar a otro bloque)'
                )
            header_preamble.append("")

        prompt_repr = "\n".join(header_preamble + row_lines)

        total_fillable += len(empty_fillable)
        sheet_structures.append(
            SheetStructure(
                name=ws.title,
                max_row=active_max_row,
                max_col=active_max_col,
                empty_fillable_coords=empty_fillable,
                merged_anchor_map=anchor_map,
                merged_span_map=span_map,
                prompt_representation=prompt_repr,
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
    sheet_maps: dict[str, tuple[dict[str, str], dict[str, str], set[int], set[int]]] = {}
    for ws in wb.worksheets:
        a_map, s_map, _ = _build_merged_maps(ws)
        _, h_rows, int_rows = _detect_protected_rows(ws, ws.max_row)
        sheet_maps[ws.title] = (a_map, s_map, h_rows, int_rows)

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
        anchor_map, span_map, header_rows, internal_use_rows = sheet_maps[sheet_name]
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

        if cell.row in header_rows:
            skipped.append(
                SkippedCellChange(
                    sheet=sheet_name,
                    cell=target_coord,
                    value=value,
                    reason="Fila protegida: cabecera institucional / logo del documento.",
                )
            )
            continue

        if cell.row in internal_use_rows:
            skipped.append(
                SkippedCellChange(
                    sheet=sheet_name,
                    cell=target_coord,
                    value=value,
                    reason="Fila protegida: sección de uso interno.",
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
