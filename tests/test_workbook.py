from io import BytesIO

from openpyxl import Workbook
from openpyxl import load_workbook as load_exported_workbook

from bienestar.exports import comparison_summary_rows, comparison_summary_xlsx, person_view_pdf
from bienestar.rules import INDICATOR_RULES, REQUIRED_COLUMNS
from bienestar.workbook import compare_workbooks, load_workbook, person_evolution


def scores8(*first):
    """Completa con verde los indicadores que la prueba no necesita variar."""
    return [*first, *[3] * (len(INDICATOR_RULES) - len(first))]


def make_workbook(rows, *, sheet="Sheet1", rename=None, drop=(), extra=False, answers=None) -> bytes:
    """Crea un libro como el del formulario. Cada fila: documento, nombre, ciudad, puntajes."""
    workbook = Workbook()
    responses = workbook.active
    responses.title = sheet
    columns = [column for column in REQUIRED_COLUMNS if column not in drop]
    header = [(rename or {}).get(column, column) for column in columns]
    responses.append(header + (["Columna adicional"] if extra else []))
    for index, (person_id, name, city, scores) in enumerate(rows, start=1):
        values = {"ID": index, "Número de documento": person_id, "Nombre2": name, "Ciudad": city}
        for rule, score in zip(INDICATOR_RULES, scores, strict=True):
            values[rule["response_column"]] = (answers or {}).get(rule["label"], rule["answers"][score])
        responses.append([values.get(column) for column in columns] + (["x"] if extra else []))
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


ONE = [("123", "Persona Uno", "Costa Rica\xa0", scores8(1, 2, 3, 2))]


def test_comparison_and_total_metrics():
    entry = load_workbook("entrada.xlsx", make_workbook(ONE))
    exit_ = load_workbook(
        "salida.xlsx", make_workbook([("123", "Persona Uno", "Costa Rica", scores8(2, 1, 3, 3))])
    )
    assert entry.ok, entry.errors
    assert exit_.ok, exit_.errors
    comparison, errors = compare_workbooks(entry, exit_)
    assert not errors
    assert comparison.territories == ["Costa Rica"]
    assert comparison.territory_changes == 0

    evolution, metrics = person_evolution(comparison, "123")
    assert len(evolution) == 8
    assert metrics == {"improved": 2, "worsened": 1, "unchanged": 5, "net": 1}


def test_duplicate_identifier_is_rejected():
    workbook = load_workbook("duplicados.xlsx", make_workbook(ONE * 2))
    assert not workbook.ok
    assert any("repetidos (123)" in error for error in workbook.errors)


def test_document_correction_requires_name_and_wrong_document():
    rows = [
        ("123", "Persona Uno", "Costa Rica", scores8(1)),
        ("123", "María Dos", "Costa Rica", scores8(2)),
    ]
    workbook = load_workbook("corregido.xlsx", make_workbook(rows), (("Maria  dos", "123", "456"),))
    assert workbook.ok, workbook.errors
    assert dict(zip(workbook.people["_name"], workbook.people["_id"])) == {
        "Persona Uno": "123",
        "María Dos": "456",
    }
    assert workbook.warnings == ["Documentos corregidos automáticamente por la app: 1."]


def test_unpaired_people_are_listed():
    entry = load_workbook(
        "entrada.xlsx", make_workbook([*ONE, ("789", "Sin Salida", "Costa Rica", scores8(1))])
    )
    exit_ = load_workbook(
        "salida.xlsx", make_workbook([*ONE, ("456", "Sin Entrada", "Villagorgona", scores8(1))])
    )
    comparison, _ = compare_workbooks(entry, exit_)
    assert comparison.only_entry.values.tolist() == [["Sin Salida", "789", "Costa Rica"]]
    assert comparison.only_exit.values.tolist() == [["Sin Entrada", "456", "Villagorgona"]]


def test_other_sheet_name_is_rejected():
    workbook = load_workbook("hoja.xlsx", make_workbook(ONE, sheet="RESPUESTAS"))
    assert not workbook.ok
    assert "Sheet1" in workbook.errors[0]


def test_each_required_column_is_mandatory():
    for column in REQUIRED_COLUMNS:
        workbook = load_workbook("falta.xlsx", make_workbook(ONE, drop=(column,)))
        assert workbook.errors == [f"Falta la columna '{column}' en la hoja Sheet1."]


def test_wrong_document_header_is_rejected():
    workbook = load_workbook(
        "encabezado.xlsx", make_workbook(ONE, rename={"Número de documento": "Nombre23"})
    )
    assert workbook.errors == ["Falta la columna 'Número de documento' en la hoja Sheet1."]


def test_additional_columns_are_ignored():
    workbook = load_workbook("adicional.xlsx", make_workbook(ONE, extra=True))
    assert workbook.ok, workbook.errors


def test_unknown_answer_is_rejected():
    workbook = load_workbook(
        "respuesta.xlsx", make_workbook(ONE, answers={"Búsqueda de apoyo": "Otra respuesta"})
    )
    assert not workbook.ok
    assert "Búsqueda de apoyo" in workbook.errors[0]


def test_territory_filter_and_downloads():
    entry = load_workbook(
        "entrada.xlsx",
        make_workbook(
            [
                ("00123", "Persona Uno", "Costa Rica", scores8(1, 2, 3, 2)),
                ("00456", "Persona Dos", "Costa Rica", scores8(3, 3, 2, 1)),
            ]
        ),
    )
    exit_ = load_workbook(
        "salida.xlsx",
        make_workbook(
            [
                ("00123", "Persona Uno", "Costa Rica", scores8(2, 1, 3, 3)),
                ("00456", "Persona Dos", "Villagorgona", scores8(2, 3, 2, 2)),
            ]
        ),
    )
    comparison, errors = compare_workbooks(entry, exit_)
    assert not errors
    assert comparison.territories == ["Costa Rica", "Villagorgona"]
    assert comparison.territory_changes == 1
    assert [row["Nombre"] for row in comparison_summary_rows(comparison)] == ["Persona Dos", "Persona Uno"]

    filtered = comparison.filter_territory("Villagorgona")
    exported = load_exported_workbook(BytesIO(comparison_summary_xlsx(filtered)), read_only=True)
    values = list(exported["Resumen"].values)
    exported.close()
    assert values == [
        ("Nombre", "Cédula", "Territorio", "Mejoran", "Empeoran", "No cambian", "Resultado neto"),
        ("Persona Dos", "00456", "Villagorgona", 1, 1, 6, 0),
    ]

    evolution, metrics = person_evolution(comparison, "00123")
    pdf_bytes = person_view_pdf("Persona Uno", "Costa Rica", evolution, metrics)
    assert pdf_bytes.startswith(b"%PDF")
    assert len(pdf_bytes) > 2_000
