from __future__ import annotations

import streamlit as st

from bienestar.exports import comparison_summary_xlsx, person_view_pdf
from bienestar.visualization import APP_CSS, LEGEND_HTML, evolution_html, summary_html
from bienestar.workbook import compare_workbooks, load_workbook, normalize_label, person_evolution


st.set_page_config(
    page_title="Evaluación Conversaciones para el alma",
    page_icon="🟢",
    layout="wide",
)
st.markdown(APP_CSS, unsafe_allow_html=True)


@st.cache_data(show_spinner=False)
def parse_uploaded_workbook(filename: str, content: bytes, corrections: tuple):
    return load_workbook(filename, content, corrections)


def document_corrections() -> tuple:
    """Lee las correcciones de los secretos de Streamlit: el repositorio es público y no debe tener cédulas."""
    try:
        rows = st.secrets.get("document_corrections", [])
    except FileNotFoundError:
        return ()
    return tuple((row["name"], row["wrong"], row["correct"]) for row in rows)


def show_validation(title: str, workbook) -> None:
    if workbook.ok:
        st.success(f"{title}: archivo válido · {len(workbook.people)} personas · {len(workbook.indicators)} indicadores")
    else:
        st.error(f"{title}: el archivo requiere revisión")
    for message in workbook.errors:
        st.error(message, icon="🚫")
    for message in workbook.warnings:
        st.warning(message, icon="⚠️")


corrections = document_corrections()

st.title("Evaluación Conversaciones para el alma")
st.markdown(
    '<p class="app-subtitle">Compare la medición de entrada y salida de cada persona. Los archivos se procesan en memoria y no se guardan.</p>',
    unsafe_allow_html=True,
)

if "validated_files" not in st.session_state:
    st.session_state.validated_files = None

if st.session_state.validated_files is None:
    entry_file = st.file_uploader(
        "1. Cargue el archivo de entrada",
        type=("xlsx", "xlsm"),
        key="entry_file",
    )

    if entry_file is None:
        st.info("La aplicación comenzará validando la hoja Sheet1 y sus columnas en el archivo de entrada.")
        st.stop()

    entry = parse_uploaded_workbook(entry_file.name, entry_file.getvalue(), corrections)
    show_validation("Entrada", entry)
    if not entry.ok:
        st.stop()

    exit_file = st.file_uploader(
        "2. Cargue el archivo de salida",
        type=("xlsx", "xlsm"),
        key="exit_file",
    )
    if exit_file is None:
        st.info("El archivo de entrada está listo. Cargue ahora el archivo de salida.")
        st.stop()

    exit_data = parse_uploaded_workbook(exit_file.name, exit_file.getvalue(), corrections)
    show_validation("Salida", exit_data)
    if not exit_data.ok:
        st.stop()

    st.session_state.validated_files = {
        "entry_name": entry_file.name,
        "entry_content": entry_file.getvalue(),
        "exit_name": exit_file.name,
        "exit_content": exit_file.getvalue(),
    }
    st.rerun()

stored_files = st.session_state.validated_files
entry = parse_uploaded_workbook(stored_files["entry_name"], stored_files["entry_content"], corrections)
exit_data = parse_uploaded_workbook(stored_files["exit_name"], stored_files["exit_content"], corrections)

comparison, comparison_errors = compare_workbooks(entry, exit_data)
if comparison_errors:
    for message in comparison_errors:
        st.error(message, icon="🚫")
    st.stop()

status_column, action_column = st.columns([5, 1])
with status_column:
    st.success(f"Comparación lista · {len(comparison.people)} personas presentes en ambos momentos")
with action_column:
    if st.button("Cambiar archivos", use_container_width=True):
        st.session_state.validated_files = None
        st.session_state.pop("entry_file", None)
        st.session_state.pop("exit_file", None)
        st.rerun()
for moment, workbook in (("Entrada", entry), ("Salida", exit_data)):
    for message in workbook.warnings:
        st.info(f"{moment}: {message}")
unpaired_groups = [
    (found, missing, people)
    for found, missing, people in (
        ("entrada", "salida", comparison.only_entry),
        ("salida", "entrada", comparison.only_exit),
    )
    if len(people)
]
if unpaired_groups:
    lines = []
    for found, missing, people in unpaired_groups:
        by_territory = ", ".join(
            f"{name}: {count}" for name, count in people["_territory"].value_counts().sort_index().items()
        )
        lines.append(f"- **{len(people)}** en el archivo de {found}, pero no en el de {missing} ({by_territory}).")
    st.warning(
        "**Hay personas que no se pueden comparar porque su documento está en un solo archivo:**\n\n"
        + "\n".join(lines)
        + "\n\nPuede ser que falte una de las dos mediciones, que el otro archivo no incluya ese territorio "
        "o que el documento esté escrito distinto."
    )
    with st.expander("Ver quiénes son"):
        for found, missing, people in unpaired_groups:
            st.markdown(f"**Están en {found} y faltan en {missing}**")
            st.dataframe(
                people.rename(columns={"_name": "Nombre", "_id": "Documento", "_territory": "Territorio"}),
                hide_index=True,
                use_container_width=True,
            )

if comparison.territory_changes:
    st.warning(
        f"{comparison.territory_changes} personas tienen una ciudad distinta en entrada y salida. "
        "Se usa la de salida."
    )

ALL_TERRITORIES = "Todos"
territory = st.selectbox(
    "Filtre por territorio",
    options=[ALL_TERRITORIES, *comparison.territories],
)
if territory != ALL_TERRITORIES:
    comparison = comparison.filter_territory(territory)
st.caption(f"{len(comparison.people)} personas en la selección. El Excel se descarga con este mismo filtro.")

labels = {}
for _, row in comparison.people.iterrows():
    last_digits = row["_id"][-4:] if len(row["_id"]) >= 4 else row["_id"]
    labels[row["_id"]] = f"{row['_display_name']} · documento terminado en {last_digits}"

selected_id = st.selectbox(
    "Seleccione una persona",
    options=comparison.people["_id"].tolist(),
    format_func=lambda value: labels[value],
)

selected_row = comparison.people.loc[comparison.people["_id"] == selected_id].iloc[0]
st.subheader(selected_row["_display_name"])
st.caption(f"Territorio: {selected_row['_territory']}")
st.markdown(LEGEND_HTML, unsafe_allow_html=True)

evolution, metrics = person_evolution(comparison, selected_id)
st.markdown(evolution_html(evolution), unsafe_allow_html=True)
st.markdown(summary_html(metrics), unsafe_allow_html=True)

pdf_bytes = person_view_pdf(
    selected_row["_display_name"], selected_row["_territory"], evolution, metrics
)
xlsx_bytes = comparison_summary_xlsx(comparison)
safe_name = "".join(
    character
    for character in selected_row["_display_name"]
    if character.isalnum() or character in " _-"
).strip()
territory_suffix = "" if territory == ALL_TERRITORIES else "_" + normalize_label(territory).replace(" ", "_")
download_pdf, download_xlsx = st.columns(2)
with download_pdf:
    st.download_button(
        "Descargar vista individual en PDF",
        data=pdf_bytes,
        file_name=f"evaluacion_{safe_name or selected_id}.pdf",
        mime="application/pdf",
        use_container_width=True,
    )
with download_xlsx:
    st.download_button(
        "Descargar resumen de personas en Excel"
        if territory == ALL_TERRITORIES
        else f"Descargar resumen de {territory} en Excel",
        data=xlsx_bytes,
        file_name=f"resumen_personas_comparables{territory_suffix}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
