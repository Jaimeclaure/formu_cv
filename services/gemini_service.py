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
    """Asignación exacta de un valor extraído del contexto a una celda vacía del Excel."""

    sheet: str = Field(
        description="Nombre exacto de la hoja del libro Excel."
    )
    cell: str = Field(
        description="Coordenada exacta de la celda vacía marcada como [VACÍO] (ej. B20, C20, D6, E34). Para celdas combinadas como D6[D6:E6], usar siempre la celda ancla superior izquierda (D6)."
    )
    value: str = Field(
        description="Valor conciso y fiel extraído EXCLUSIVAMENTE del PDF o del Markdown de datos personales."
    )


class ExcelFillPlan(BaseModel):
    """Plan estructurado de autocompletado de celdas del formulario Excel."""

    fills: list[CellFill] = Field(
        default_factory=list,
        description="Lista de celdas vacías a rellenar con información verificable de las fuentes proporcionadas.",
    )
    unfilled_notes: list[str] = Field(
        default_factory=list,
        description="Lista breve de secciones o campos que se dejaron intencionalmente vacíos porque el dato no figura en las fuentes o corresponde a uso interno/evaluador.",
    )


@dataclass
class GeminiFillResponse:
    """Resultado de la llamada a Gemini 2.5 con métricas de ejecución."""

    fills: list[dict[str, str]]
    unfilled_notes: list[str]
    model: str
    latency_seconds: float


SYSTEM_INSTRUCTION = """Eres un especialista en extracción documental y autocompletado estricto de formularios Excel a partir de un Currículum Vitae (CV) en PDF y, opcionalmente, un archivo Markdown Maestro de Contexto y Datos Personales Verificados.

REGLAS OBLIGATORIAS (CERO ALUCINACIONES):
1. FUENTES PERMITIDAS Y PRIORIDAD DEL MARKDOWN MAESTRO:
   - Utiliza EXCLUSIVAMENTE información explícitamente presente en los documentos proporcionados (el PDF del CV y, si existe, la sección `### CONTEXTO MAESTRO Y DATOS PERSONALES VERIFICADOS (Markdown — Prioridad Alta)`).
   - PRIORIDAD DE DATOS: Cuando se proporcione el Markdown Maestro, úsalo como fuente principal y complementaria al PDF del CV para datos personales (nombres, apellidos, C.I., expedido en, nacionalidad, fecha de nacimiento, estado civil, dirección, teléfono fijo, celular, correo, página web, NIT, disponibilidad horaria), certificaciones, formación académica/posgrado, experiencia profesional y el desglose individual de asignaturas dictadas en experiencia docente.
   - Si existe conflicto entre el PDF y el Markdown Maestro, prioriza el Markdown Maestro.
   - JAMÁS inventes, supongas ni completes datos ausentes en las fuentes. Si un dato no aparece en ninguno de los documentos, NO incluyas esa celda en `fills`.
2. PROTECCIÓN DE CABECERA INSTITUCIONAL Y CELDAS PERMITIDAS:
   - NUNCA escribas datos personales ni ningún otro contenido en la cabecera superior del documento (filas de título, logo o código institucional como `DE.01.00.02 Rev-04`, marcadas como `[CABECERA INSTITUCIONAL PROTEGIDA]`).
   - Solo puedes escribir en celdas explícitamente marcadas como `[VACÍO...]`. NUNCA propongas modificar celdas que ya contienen texto, etiquetas, encabezados o `<FÓRMULA: ...>`.
   - Para celdas combinadas como `D6[D6:E6]`, devuelve únicamente la coordenada ancla superior izquierda (`D6`).
3. CORRESPONDENCIA ESTRICTA CON ENCABEZADOS DE COLUMNA (PROHIBIDO DESPLAZAR COLUMNAS):
   - Cada celda vacía de tabla indica su columna exacta (`[VACÍO -> Col: "..."]`) y cada tabla lista `[ENCABEZADOS DE TABLA]`.
   - Verifica SIEMPRE que cada valor coincida estrictamente con el encabezado de esa columna. Por ejemplo, en Formación Académica: `Col B = "Grado académico"` recibe el grado (ej. `"Licenciatura"`), `Col C:D = "Título obtenido"` recibe el nombre del título (ej. `"Diseño Gráfico"` o `"Licenciatura en Diseño Gráfico"`), `Col E = "Año"` recibe el año (ej. `"2011"`), y `Col F:G = "Universidad"` recibe la universidad. NUNCA pongas el grado en la columna del título dejando vacía la columna del grado.
4. LÍMITE ESTRICTO DE BLOQUES VERTICALES / CATEGORÍAS (PROHIBIDO DESBORDAR O REUBICAR):
   - Respeta estrictamente las etiquetas `[Bloque: ...]` y el resumen `[BLOQUES VERTICALES / CATEGORÍAS CON LÍMITE ESTRICTO DE FILAS]`.
   - REGLA INQUEBRANTABLE: JAMÁS coloques un registro de una categoría en filas de otra categoría, ni siquiera "para no perderlo". Por ejemplo, un Diplomado NUNCA puede escribirse en `ESPECIALIDAD`, `MAESTRIA` ni `DOCTORADO`.
   - Si en las fuentes hay más registros de una categoría que filas disponibles en su bloque (por ejemplo, 4 Diplomados cuando `DIPLOMADO` solo tiene 3 filas), llena ÚNICAMENTE las filas permitidas de ese bloque con los más recientes o relevantes, DESCARTA los excedentes de `fills` y repórtalos solo en `unfilled_notes`. Deja vacías las filas de cualquier otro bloque que no tenga registros propios de su categoría.
5. CELDAS COMBINADAS MULTI-ENCABEZADO (NO PERDER DATOS):
   - Cuando una celda esté marcada como `[VACÍO -> CELDA COMBINADA MULTI-ENCABEZADO: "Encabezado1" + "Encabezado2" -> CONCATENAR AMBOS VALORES]` (por ejemplo, `E34[E34:G34]` cubriendo `"Año"` + `"Universidad"`), DEBES concatenar ambos datos en esa única celda (ej. `"En curso (2027) - Universidad Católica Boliviana"`) para no perder ninguno de los dos valores.
6. DESPLIEGUE FILA POR FILA DESDE TABLAS MARKDOWN Y CV (1 REGISTRO POR FILA):
   - En tablas con múltiples filas vacías disponibles (Experiencia Docente en Pregrado/Posgrado, Experiencia Profesional, Formación Académica, Posgrados, Idiomas, etc.), despliega **1 registro por fila** aprovechando las filas libres.
   - Cuando el Markdown Maestro contenga una tabla con múltiples registros (por ejemplo, la lista individual de asignaturas dictadas en UPDS, UCATEC y CCA), despliega **1 asignatura por fila** en las filas disponibles de la sección correspondiente del Excel (ej. Sección 5: Experiencia Docente en Pregrado, filas 56-67), priorizando las más recientes o relevantes hasta llenar el límite de filas de esa tabla, sin agrupar múltiples materias ni múltiples universidades en una misma celda.
7. SECCIONES DE USO INTERNO Y CAMPOS NO APLICABLES:
   - Mantén SIEMPRE vacías las secciones marcadas como `(uso interno)` o `[USO INTERNO PROTEGIDO]` (como Observaciones/Conclusiones, Continúa en el proceso, Persona que realizó la preselección, Cargo del evaluador), así como `FOTOGRAFÍA` y `FIRMA`.
   - Para idiomas con calificación numérica (1 a 10), aplica equivalencia estándar solo para idiomas declarados (Nativo -> 10; C2 -> 10; C1 -> 9; B2 -> 8; B1 -> 6; A2 -> 4; A1 -> 2).
8. CONCISIÓN Y FORMATO:
   - Devuelve valores limpios, sin comillas innecesarias, sin viñetas ni explicaciones dentro de las celdas.
"""


def generate_excel_fill_plan(
    api_key: str,
    pdf_text: str,
    excel_structure_text: str,
    model_name: str = DEFAULT_MODEL,
    extra_instructions: str = "",
    personal_data_md: str = "",
) -> GeminiFillResponse:
    """Invoca Gemini 2.5 con Structured Outputs para mapear PDF (+ Markdown maestro opcional) al Excel."""
    clean_key = (api_key or "").strip()
    if not clean_key:
        raise ValueError(
            "Falta la API Key de Gemini. Ingrésala en la barra lateral o configúrala en st.secrets / GEMINI_API_KEY."
        )

    if model_name not in AVAILABLE_MODELS:
        model_name = DEFAULT_MODEL

    prompt_sections: list[str] = []
    if personal_data_md and personal_data_md.strip():
        prompt_sections.append(
            "### CONTEXTO MAESTRO Y DATOS PERSONALES VERIFICADOS (Markdown — Prioridad Alta)\n"
            f"{personal_data_md.strip()}"
        )

    prompt_sections.append(
        "=== CONTENIDO COMPLETO DEL CV (PDF) ===\n"
        f"{pdf_text}"
    )
    prompt_sections.append(
        "=== ESTRUCTURA DEL FORMULARIO EXCEL ===\n"
        f"{excel_structure_text}"
    )
    if extra_instructions.strip():
        prompt_sections.append(
            "=== INSTRUCCIONES ADICIONALES DEL USUARIO ===\n"
            f"{extra_instructions.strip()}"
        )

    user_prompt = "\n\n".join(prompt_sections) + "\n"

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
