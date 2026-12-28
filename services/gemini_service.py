"""Servicio de integración con la API de Gemini 2.5 (Structured Outputs).

Utiliza el SDK oficial ``google-genai`` (ya instalado en el entorno) con
esquemas Pydantic para garantizar respuestas JSON estrictas y deterministas
(``temperature=0.0``).
"""

from __future__ import annotations

import time
from dataclasses import dataclass

from google import genai
from google.genai import types
from pydantic import BaseModel, Field


AVAILABLE_MODELS: list[str] = [
    "gemini-2.5-flash",
    "gemini-2.5-pro",
]

DEFAULT_MODEL: str = "gemini-2.5-flash"


class CellFill(BaseModel):
    """Asignación exacta de un valor extraído del PDF a una celda vacía del Excel."""

    sheet: str = Field(
        description="Nombre exacto de la hoja del libro Excel."
    )
    cell: str = Field(
        description="Coordenada exacta de la celda vacía marcada como [VACÍO] (ej. C6, D6, F20). Para celdas combinadas como D6[D6:E6], usar siempre la celda ancla superior izquierda (D6)."
    )
    value: str = Field(
        description="Valor conciso y fiel extraído EXCLUSIVAMENTE del PDF."
    )


class ExcelFillPlan(BaseModel):
    """Plan estructurado de autocompletado de celdas del formulario Excel."""

    fills: list[CellFill] = Field(
        default_factory=list,
        description="Lista de celdas vacías a rellenar con información verificable del PDF.",
    )
    unfilled_notes: list[str] = Field(
        default_factory=list,
        description="Lista breve de secciones o campos que se dejaron intencionalmente vacíos porque el dato no figura en el PDF o corresponde a uso interno/evaluador.",
    )


@dataclass
class GeminiFillResponse:
    """Resultado de la llamada a Gemini 2.5 con métricas de ejecución."""

    fills: list[dict[str, str]]
    unfilled_notes: list[str]
    model: str
    latency_seconds: float


SYSTEM_INSTRUCTION = """Eres un especialista en extracción documental y autocompletado estricto de formularios Excel a partir de un Currículum Vitae (CV) en PDF.

REGLAS OBLIGATORIAS (CERO ALUCINACIONES):
1. FUENTE ÚNICA: Utiliza EXCLUSIVAMENTE información explícitamente presente en el texto del PDF proporcionado. JAMÁS inventes, supongas ni completes datos que no aparezcan en el PDF (por ejemplo: número de C.I./DNI, expedición, NIT, fecha de nacimiento, estado civil, dirección exacta, teléfono fijo, disponibilidad horaria, publicaciones o premios inexistentes). Si un dato no está en el PDF, NO incluyas esa celda en `fills`.
2. CELDAS PERMITIDAS: Solo puedes escribir en celdas explícitamente marcadas como `[VACÍO]`. NUNCA propongas modificar celdas que ya contienen texto, etiquetas, encabezados o `<FÓRMULA: ...>`.
3. CELDAS COMBINADAS: Cuando veas `D6[D6:E6]=[VACÍO]`, la coordenada exacta a devolver es únicamente la celda ancla `D6`.
4. CAMPOS DE USO INTERNO O NO APLICABLES: Deja SIEMPRE vacíos los campos de fotografía (`FOTOGRAFÍA`), firmas (`FIRMA`), evaluaciones internas (`uso interno`, `OBSERVACIONES / CONCLUSIONES`, `CONTINÚA EN EL PROCESO`, `PERSONA QUE REALIZÓ LA PRESELECCIÓN`, `CARGO` del evaluador) y disponibilidad horaria si no consta en el CV.
5. DESGLOSE FIEL DE DATOS:
   - Si el formulario separa `Nombres`, `Apellido paterno` y `Apellido materno`, separa correctamente el nombre completo del CV en esas tres celdas.
   - Si una sección agrupa categorías (por ejemplo: Licenciatura en Formación Académica; Diplomado, Especialidad, Maestría y Doctorado en Posgrado), ubica cada título exactamente en su subsección y fila correspondiente sin mezclar categorías y sin exceder las filas disponibles de esa subsección.
   - Si el formulario tiene tablas de Experiencia Docente (Pregrado/Posgrado) y Experiencia Profesional, distribuye cada experiencia en la sección que corresponda según el CV, una fila por registro, respetando las columnas (Asignatura/Institución, Cargo, Carrera/Universidad, Fecha inicio, Fecha conclusión o Periodo).
   - Si una sección de idiomas pide calificación numérica (ej. 1 a 10) y el CV indica nivel (ej. Nativo -> 10; C2 -> 10; C1 -> 9; B2 -> 8; B1 -> 6; A2 -> 4; A1 -> 2), aplica esa equivalencia estándar solo para los idiomas declarados en el CV.
6. CONCISIÓN Y FORMATO: Devuelve valores limpios, sin comillas innecesarias, sin viñetas ni explicaciones dentro de las celdas.
"""


def generate_excel_fill_plan(
    api_key: str,
    pdf_text: str,
    excel_structure_text: str,
    model_name: str = DEFAULT_MODEL,
    extra_instructions: str = "",
) -> GeminiFillResponse:
    """Invoca Gemini 2.5 con Structured Outputs para mapear el PDF al formulario Excel."""
    clean_key = (api_key or "").strip()
    if not clean_key:
        raise ValueError(
            "Falta la API Key de Gemini. Ingrésala en la barra lateral o configúrala en st.secrets / GEMINI_API_KEY."
        )

    if model_name not in AVAILABLE_MODELS:
        model_name = DEFAULT_MODEL

    user_prompt = (
        "=== CONTENIDO COMPLETO DEL CV (PDF) ===\n"
        f"{pdf_text}\n\n"
        "=== ESTRUCTURA DEL FORMULARIO EXCEL ===\n"
        f"{excel_structure_text}\n"
    )
    if extra_instructions.strip():
        user_prompt += (
            "\n=== INSTRUCCIONES ADICIONALES DEL USUARIO ===\n"
            f"{extra_instructions.strip()}\n"
        )

    client = genai.Client(api_key=clean_key)
    start_time = time.perf_counter()

    try:
        response = client.models.generate_content(
            model=model_name,
            contents=user_prompt,
            config=types.GenerateContentConfig(
                system_instruction=SYSTEM_INSTRUCTION,
                temperature=0.0,
                response_mime_type="application/json",
                response_schema=ExcelFillPlan,
            ),
        )
    except Exception as exc:
        msg = str(exc)
        lower_msg = msg.lower()
        if "401" in lower_msg or "403" in lower_msg or "api key" in lower_msg or "permission" in lower_msg:
            raise RuntimeError("API Key de Gemini inválida o sin permisos (401/403). Verifica tu clave.") from exc
        if "429" in lower_msg or "quota" in lower_msg or "resource_exhausted" in lower_msg:
            raise RuntimeError("Límite de cuota o peticiones alcanzado en Gemini API (429). Intenta de nuevo en unos segundos.") from exc
        raise RuntimeError(f"Error al comunicarse con Gemini API ({model_name}): {msg}") from exc

    latency = round(time.perf_counter() - start_time, 2)

    parsed: ExcelFillPlan | None = getattr(response, "parsed", None)
    if parsed is None:
        raw_text = (getattr(response, "text", None) or "").strip()
        if not raw_text:
            raise RuntimeError("Gemini devolvió una respuesta vacía.")
        parsed = ExcelFillPlan.model_validate_json(raw_text)

    fills_dicts = [
        {"sheet": item.sheet, "cell": item.cell, "value": item.value}
        for item in parsed.fills
        if item.cell.strip() and item.value.strip()
    ]

    return GeminiFillResponse(
        fills=fills_dicts,
        unfilled_notes=parsed.unfilled_notes,
        model=model_name,
        latency_seconds=latency,
    )
