"""Aplicación web en Streamlit para autocompletar formularios Excel (.xlsx)
utilizando exclusivamente el contexto de un CV en PDF mediante Gemini 2.5 API.
"""

from __future__ import annotations

import os
from pathlib import Path

import pandas as pd
import streamlit as st
from dotenv import load_dotenv

from services.excel_service import (
    analyze_excel_structure,
    apply_fills_to_excel,
    build_sheet_preview_rows,
)
from services.gemini_service import (
    AVAILABLE_MODELS,
    DEFAULT_MODEL,
    generate_excel_fill_plan,
)
from services.pdf_service import extract_pdf_content

# Carga opcional de variables de entorno desde .env local (sin sobrescribir entorno existente)
load_dotenv(Path(__file__).resolve().parent / ".env", override=False)

st.set_page_config(
    page_title="FormuCV · Autocompletado Excel con Gemini 2.5",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Estilos sutiles para mejorar contraste y jerarquía visual en modo oscuro
st.markdown(
    """
    <style>
    .block-container { padding-top: 1.75rem; padding-bottom: 2.5rem; }
    .hero-subtitle {
        color: #9CA3AF;
        font-size: 1.02rem;
        margin-top: -0.4rem;
        margin-bottom: 1.25rem;
    }
    .status-pill {
        display: inline-block;
        padding: 0.2rem 0.65rem;
        border-radius: 999px;
        font-size: 0.8rem;
        font-weight: 600;
        border: 1px solid rgba(16, 185, 129, 0.4);
        background: rgba(16, 185, 129, 0.12);
        color: #34D399;
    }
    .status-pill-warn {
        border: 1px solid rgba(245, 158, 11, 0.45);
        background: rgba(245, 158, 11, 0.12);
        color: #FBBF24;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def resolve_api_key(ui_input: str) -> tuple[str, str]:
    """Resuelve la API Key con prioridad: interfaz -> st.secrets -> variable de entorno."""
    if ui_input and ui_input.strip():
        return ui_input.strip(), "Interfaz web"

    try:
        secret_key = st.secrets.get("GEMINI_API_KEY", "")
        if secret_key and str(secret_key).strip():
            return str(secret_key).strip(), "st.secrets"
    except Exception:
        # st.secrets puede no existir en entornos locales sin .streamlit/secrets.toml
        pass

    env_key = os.getenv("GEMINI_API_KEY", "").strip()
    if env_key:
        return env_key, "Variable de entorno / .env"

    return "", "Sin configurar"


def build_output_filename(original_name: str) -> str:
    stem = Path(original_name).stem
    return f"{stem}_completado.xlsx"


# ---------------------------------------------------------------------------
# Barra lateral: Configuración de Gemini 2.5
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("⚙️ Configuración")

    api_key_input = st.text_input(
        "Gemini API Key",
        type="password",
        placeholder="AIza... (vacío = usar st.secrets o .env)",
        help=(
            "Ingresa tu clave de Google AI Studio. Si la dejas vacía, la app buscará "
            "automáticamente GEMINI_API_KEY en st.secrets o en el entorno local."
        ),
    )

    active_api_key, key_source = resolve_api_key(api_key_input)
    if active_api_key:
        st.markdown(
            f'<span class="status-pill">✓ API Key lista ({key_source})</span>',
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            '<span class="status-pill status-pill-warn">⚠ Falta API Key</span>',
            unsafe_allow_html=True,
        )

    st.divider()

    selected_model = st.selectbox(
        "Modelo Gemini 2.5",
        options=AVAILABLE_MODELS,
        index=AVAILABLE_MODELS.index(DEFAULT_MODEL),
        help=(
            "gemini-2.5-flash ofrece la mejor velocidad y costo. "
            "Usa gemini-2.5-pro para formularios muy densos o complejos."
        ),
    )

    extra_instructions = st.text_area(
        "Instrucciones adicionales (opcional)",
        placeholder="Ej.: Para asignaturas a las que postula, sugiere áreas afines al CV solo si se indica explícitamente...",
        height=100,
        help="Reglas opcionales adicionales que se enviarán al modelo sin romper la política de cero alucinaciones.",
    )

    st.divider()
    st.caption(
        "🔒 **Privacidad y fidelidad:** El archivo Excel se modifica en memoria "
        "conservando estilos, celdas combinadas, imágenes y fórmulas. Solo se "
        "escriben datos presentes en el PDF."
    )


# ---------------------------------------------------------------------------
# Encabezado principal
# ---------------------------------------------------------------------------
st.title("📄 FormuCV · Autocompletado de Formularios Excel")
st.markdown(
    '<p class="hero-subtitle">'
    "Sube un CV en PDF y un formulario Excel (.xlsx). Gemini 2.5 extraerá los datos "
    "del PDF y rellenará cada casilla respetando estrictamente el formato original."
    "</p>",
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Carga de archivos
# ---------------------------------------------------------------------------
col_pdf, col_excel = st.columns(2, gap="large")

with col_pdf:
    st.subheader("1. CV de contexto (PDF)")
    uploaded_pdf = st.file_uploader(
        "Sube el archivo PDF con el currículum",
        type=["pdf"],
        key="pdf_uploader",
        help="Solo archivos PDF con texto seleccionable.",
    )

with col_excel:
    st.subheader("2. Formulario objetivo (Excel)")
    uploaded_excel = st.file_uploader(
        "Sube el formulario en formato .xlsx",
        type=["xlsx"],
        key="excel_uploader",
        help="Se preservarán estilos, fuentes, bordes, celdas combinadas e imágenes.",
    )


# Reiniciar resultado almacenado si el usuario cambia cualquiera de los dos archivos
current_signature = (
    (uploaded_pdf.name, uploaded_pdf.size) if uploaded_pdf else None,
    (uploaded_excel.name, uploaded_excel.size) if uploaded_excel else None,
)
if st.session_state.get("last_files_signature") != current_signature:
    st.session_state["last_files_signature"] = current_signature
    st.session_state.pop("last_result", None)


# Vista previa rápida al cargar archivos
pdf_preview_data = None
excel_preview_data = None

if uploaded_pdf is not None:
    try:
        pdf_preview_data = extract_pdf_content(uploaded_pdf.getvalue())
        with col_pdf:
            st.caption(
                f"📑 {pdf_preview_data.page_count} página(s) · "
                f"{pdf_preview_data.char_count:,} caracteres · "
                f"Motor: `{pdf_preview_data.extractor}`"
            )
            for warn in pdf_preview_data.warnings:
                st.warning(warn)
            with st.expander("Ver texto extraído del PDF", expanded=False):
                st.text_area(
                    "Contenido PDF",
                    value=pdf_preview_data.text,
                    height=220,
                    disabled=True,
                    label_visibility="collapsed",
                )
    except Exception as err:
        with col_pdf:
            st.error(f"Error al leer el PDF: {err}")

if uploaded_excel is not None:
    try:
        excel_preview_data = analyze_excel_structure(uploaded_excel.getvalue())
        with col_excel:
            sheet_names = ", ".join(s.name for s in excel_preview_data.sheets)
            st.caption(
                f"📊 {len(excel_preview_data.sheets)} hoja(s): `{sheet_names}` · "
                f"{excel_preview_data.total_fillable_cells} casillas vacías detectadas"
            )
            with st.expander("Ver mapa estructural detectado del Excel", expanded=False):
                st.text_area(
                    "Mapa Excel",
                    value=excel_preview_data.to_prompt_text(),
                    height=220,
                    disabled=True,
                    label_visibility="collapsed",
                )
    except Exception as err:
        with col_excel:
            st.error(f"Error al analizar el Excel: {err}")


st.divider()

# ---------------------------------------------------------------------------
# Ejecución del flujo principal
# ---------------------------------------------------------------------------
ready_to_run = (
    uploaded_pdf is not None
    and uploaded_excel is not None
    and pdf_preview_data is not None
    and excel_preview_data is not None
)

run_btn = st.button(
    "✨ Autocompletar Formulario con Gemini 2.5",
    type="primary",
    use_container_width=True,
    disabled=not ready_to_run,
)

if run_btn:
    if not active_api_key:
        st.error(
            "Debes ingresar una API Key de Gemini en la barra lateral o configurarla en "
            "`st.secrets` / `GEMINI_API_KEY`."
        )
    else:
        try:
            with st.status("Procesando documentos con Gemini 2.5...", expanded=True) as status:
                st.write("1/3 · Verificando contenido extraído del PDF y mapa del Excel...")
                excel_bytes = uploaded_excel.getvalue()

                st.write(f"2/3 · Consultando `{selected_model}` (Structured Outputs)...")
                gemini_resp = generate_excel_fill_plan(
                    api_key=active_api_key,
                    pdf_text=pdf_preview_data.text,
                    excel_structure_text=excel_preview_data.to_prompt_text(),
                    model_name=selected_model,
                    extra_instructions=extra_instructions,
                )

                st.write("3/3 · Escribiendo celdas en el Excel preservando el formato original...")
                write_result = apply_fills_to_excel(
                    excel_bytes=excel_bytes,
                    fills=gemini_resp.fills,
                )

                st.session_state["last_result"] = {
                    "output_bytes": write_result.output_bytes,
                    "output_filename": build_output_filename(uploaded_excel.name),
                    "applied": write_result.applied,
                    "skipped": write_result.skipped,
                    "unfilled_notes": gemini_resp.unfilled_notes,
                    "model": gemini_resp.model,
                    "latency": gemini_resp.latency_seconds,
                    "sheet_names": [s.name for s in excel_preview_data.sheets],
                }
                status.update(
                    label=f"¡Formulario completado! {len(write_result.applied)} celdas rellenadas en {gemini_resp.latency_seconds}s.",
                    state="complete",
                    expanded=False,
                )
        except Exception as err:
            st.error(f"No se pudo completar el proceso: {err}")


# ---------------------------------------------------------------------------
# Resultados y descarga inmediata
# ---------------------------------------------------------------------------
result = st.session_state.get("last_result")
if result:
    st.subheader("3. Resultado y Descarga")

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Celdas rellenadas", len(result["applied"]))
    m2.metric("Celdas protegidas/omitidas", len(result["skipped"]))
    m3.metric("Tiempo de respuesta", f'{result["latency"]} s')
    m4.metric("Modelo", result["model"])

    st.download_button(
        label=f'⬇️ Descargar Excel Rellenado ({result["output_filename"]})',
        data=result["output_bytes"],
        file_name=result["output_filename"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    tab_applied, tab_notes, tab_preview = st.tabs(
        [
            f'✅ Cambios aplicados ({len(result["applied"])})',
            "📝 Campos dejados vacíos / Notas",
            "🔍 Vista previa del Excel",
        ]
    )

    with tab_applied:
        if result["applied"]:
            df_applied = pd.DataFrame(
                [
                    {
                        "Hoja": c.sheet,
                        "Celda": c.cell,
                        "Rango combinado": c.merged_span or "—",
                        "Valor escrito": c.value,
                    }
                    for c in result["applied"]
                ]
            )
            st.dataframe(df_applied, use_container_width=True, hide_index=True)
        else:
            st.info("No se rellenó ninguna celda. Revisa las notas del modelo o el contenido del PDF.")

        if result["skipped"]:
            with st.expander(f'Ver {len(result["skipped"])} propuestas omitidas por seguridad'):
                df_skipped = pd.DataFrame(
                    [
                        {
                            "Hoja": s.sheet,
                            "Celda": s.cell,
                            "Valor propuesto": s.value,
                            "Motivo": s.reason,
                        }
                        for s in result["skipped"]
                    ]
                )
                st.dataframe(df_skipped, use_container_width=True, hide_index=True)

    with tab_notes:
        if result["unfilled_notes"]:
            st.markdown("El modelo dejó intencionalmente vacíos los siguientes apartados:")
            for note in result["unfilled_notes"]:
                st.markdown(f"- {note}")
        else:
            st.caption("El modelo no reportó notas adicionales.")

    with tab_preview:
        selected_sheet = st.selectbox(
            "Selecciona hoja para previsualizar",
            options=result["sheet_names"],
        )
        preview_rows = build_sheet_preview_rows(result["output_bytes"], selected_sheet)
        if preview_rows:
            from openpyxl.utils import get_column_letter

            col_count = len(preview_rows[0])
            headers = ["Fila"] + [get_column_letter(i) for i in range(1, col_count)]
            df_preview = pd.DataFrame(preview_rows, columns=headers)
            st.dataframe(df_preview, use_container_width=True, hide_index=True, height=450)
        else:
            st.info("La hoja seleccionada no contiene datos visibles.")
