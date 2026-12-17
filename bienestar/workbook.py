from __future__ import annotations

from dataclasses import dataclass, field, replace
from io import BytesIO
import re
import unicodedata

import pandas as pd

from bienestar.rules import (
    ID_COLUMN,
    INDICATOR_RULES,
    NAME_COLUMN,
    REQUIRED_COLUMNS,
    SHEET_NAME,
    TERRITORY_COLUMN,
)


SCORE_NAMES = {1: "Rojo", 2: "Amarillo", 3: "Verde"}


@dataclass(frozen=True)
class Indicator:
    number: str
    dimension: str
    label: str
    answers: dict[int, str]
    response_column: str

    @property
    def key(self) -> str:
        return normalize_label(self.label)


@dataclass
class WorkbookData:
    filename: str
    indicators: list[Indicator] = field(default_factory=list)
    people: pd.DataFrame = field(default_factory=pd.DataFrame)
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.errors


@dataclass(frozen=True)
class ComparisonData:
    people: pd.DataFrame
    indicators: tuple[Indicator, ...]
    only_entry: pd.DataFrame
    only_exit: pd.DataFrame
    territory_changes: int = 0

    @property
    def territories(self) -> list[str]:
        return sorted(self.people["_territory"].unique(), key=normalize_label)

    def filter_territory(self, territory: str) -> ComparisonData:
        people = self.people.loc[self.people["_territory"] == territory].reset_index(drop=True)
        return replace(self, people=people)


def normalize_label(value: object) -> str:
    """Normaliza rótulos para encontrar hojas y columnas sin depender de tildes."""
    if value is None or pd.isna(value):
        return ""
    text = unicodedata.normalize("NFKD", str(value))
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = text.casefold().replace("º", "o").replace("°", "o")
    return " ".join(re.findall(r"[a-z0-9]+", text))


def normalize_answer(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    return " ".join(unicodedata.normalize("NFKC", str(value)).casefold().split())


def normalize_identifier(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = str(value).strip()
    if re.fullmatch(r"\d+\.0", text):
        text = text[:-2]
    compact = re.sub(r"[\s.\-]", "", text)
    return compact if compact.isdigit() else text.casefold()


def _match_required_columns(columns: list[object]) -> tuple[dict[str, str], list[str]]:
    """Ubica las columnas predeterminadas sin depender de tildes, mayúsculas o espacios."""
    found: dict[str, str] = {}
    errors: list[str] = []
    for required in REQUIRED_COLUMNS:
        key = normalize_label(required)
        matches = [column for column in columns if normalize_label(column) == key]
        if len(matches) == 1:
            found[required] = matches[0]
        elif not matches:
            errors.append(f"Falta la columna '{required}' en la hoja {SHEET_NAME}.")
        else:
            errors.append(f"La columna '{required}' está repetida en la hoja {SHEET_NAME}.")
    return found, errors


def load_workbook(
    filename: str,
    content: bytes,
    corrections: tuple[tuple[str, str, str], ...] = (),
) -> WorkbookData:
    """Lee y valida el archivo. Cada corrección es (nombre, documento errado, documento correcto)."""
    result = WorkbookData(filename=filename)
    try:
        excel = pd.ExcelFile(BytesIO(content), engine="openpyxl")
    except Exception as exc:  # pragma: no cover - depende del motor y del archivo dañado
        result.errors.append(f"No fue posible abrir el archivo como Excel: {exc}")
        return result

    sheets = [name for name in excel.sheet_names if name.strip().casefold() == SHEET_NAME.casefold()]
    if not sheets:
        result.errors.append(f"No se encontró la hoja {SHEET_NAME}, que es donde debe estar la información.")
        return result

    responses = pd.read_excel(excel, sheet_name=sheets[0], dtype=object).dropna(how="all")
    columns, column_errors = _match_required_columns(responses.columns.tolist())
    if column_errors:
        result.errors.extend(column_errors)
        return result
    if responses.empty:
        result.errors.append(f"La hoja {SHEET_NAME} no tiene respuestas.")
        return result

    indicators = [
        Indicator(**{**rule, "response_column": columns[rule["response_column"]]})
        for rule in INDICATOR_RULES
    ]
    result.indicators = indicators

    answer_columns = [indicator.response_column for indicator in indicators]
    people = responses[
        [columns[ID_COLUMN], columns[NAME_COLUMN], columns[TERRITORY_COLUMN], *answer_columns]
    ].copy()
    people["_id"] = people[columns[ID_COLUMN]].map(normalize_identifier)
    people["_name"] = people[columns[NAME_COLUMN]].fillna("").astype(str).str.strip()
    people["_territory"] = people[columns[TERRITORY_COLUMN]].map(
        lambda value: "" if pd.isna(value) else " ".join(str(value).split())
    )

    # Exige nombre y documento errado a la vez, para no tocar a otra persona con ese documento.
    corrected = 0
    for name, wrong, correct in corrections:
        match = people["_id"].eq(normalize_identifier(wrong)) & people["_name"].map(normalize_label).eq(
            normalize_label(name)
        )
        people.loc[match, "_id"] = normalize_identifier(correct)
        corrected += int(match.sum())
    if corrected:
        result.warnings.append(f"Documentos corregidos automáticamente por la app: {corrected}.")

    empty_rows = people["_id"].eq("") & people[answer_columns].isna().all(axis=1)
    if empty_rows.any():
        result.warnings.append(f"Se ignoraron {int(empty_rows.sum())} filas completamente vacías.")
        people = people.loc[~empty_rows].copy()

    missing_id = people["_id"].eq("")
    if missing_id.any():
        result.errors.append(f"Hay {int(missing_id.sum())} respuestas con datos pero sin número de documento.")
    missing_name = people["_name"].eq("")
    if missing_name.any():
        result.errors.append(f"Hay {int(missing_name.sum())} personas sin nombre en la columna {NAME_COLUMN}.")
    missing_territory = people["_territory"].eq("")
    if missing_territory.any():
        result.errors.append(f"Hay {int(missing_territory.sum())} personas sin {TERRITORY_COLUMN.lower()}.")
    duplicates = people.loc[people["_id"].ne(""), "_id"].duplicated(keep=False)
    if duplicates.any():
        result.errors.append(
            f"Hay {people.loc[duplicates, '_id'].nunique()} documentos repetidos "
            f"({', '.join(people.loc[duplicates, '_id'].unique())}); debe existir una fila por persona y momento."
        )

    for indicator in indicators:
        lookup = {
            normalize_answer(answer): score for score, answer in indicator.answers.items()
        }
        normalized_answers = people[indicator.response_column].map(normalize_answer)
        score_column = f"score::{indicator.key}"
        people[score_column] = normalized_answers.map(lookup)
        missing = normalized_answers.eq("")
        unmatched = normalized_answers.ne("") & people[score_column].isna()
        if missing.any():
            result.errors.append(
                f"'{indicator.label}' tiene {int(missing.sum())} respuestas vacías."
            )
        if unmatched.any():
            result.errors.append(
                f"'{indicator.label}' tiene {int(unmatched.sum())} respuestas que no coinciden con las reglas de la evaluación."
            )

    result.people = people.reset_index(drop=True)
    return result


def _unpaired(people: pd.DataFrame, other_ids: set[str]) -> pd.DataFrame:
    """Personas cuyo documento no está en el otro archivo."""
    unpaired = people.loc[~people["_id"].isin(other_ids), ["_name", "_id", "_territory"]]
    return unpaired.sort_values(["_territory", "_name"], key=lambda series: series.str.casefold()).reset_index(
        drop=True
    )


def compare_workbooks(entry: WorkbookData, exit_: WorkbookData) -> tuple[ComparisonData | None, list[str]]:
    errors: list[str] = []
    if not entry.ok or not exit_.ok:
        return None, ["Los dos archivos deben superar sus validaciones antes de compararlos."]
    entry_ids = set(entry.people["_id"])
    exit_ids = set(exit_.people["_id"])
    common_ids = entry_ids & exit_ids
    if not common_ids:
        return None, ["No hay personas comunes entre los archivos de entrada y salida."]

    entry_columns = ["_id", "_name", "_territory"] + [f"score::{indicator.key}" for indicator in entry.indicators]
    exit_columns = ["_id", "_name", "_territory"] + [f"score::{indicator.key}" for indicator in exit_.indicators]
    merged = entry.people[entry_columns].merge(
        exit_.people[exit_columns],
        on="_id",
        how="inner",
        suffixes=("_entry", "_exit"),
        validate="one_to_one",
    )
    merged["_display_name"] = merged["_name_exit"].where(
        merged["_name_exit"].str.strip().ne(""), merged["_name_entry"]
    )
    merged["_territory"] = merged["_territory_exit"]
    territory_changes = merged["_territory_entry"].map(normalize_label).ne(
        merged["_territory_exit"].map(normalize_label)
    )
    return (
        ComparisonData(
            people=merged.sort_values("_display_name", key=lambda series: series.str.casefold()).reset_index(drop=True),
            indicators=tuple(entry.indicators),
            only_entry=_unpaired(entry.people, exit_ids),
            only_exit=_unpaired(exit_.people, entry_ids),
            territory_changes=int(territory_changes.sum()),
        ),
        errors,
    )


def person_evolution(comparison: ComparisonData, person_id: str) -> tuple[list[dict], dict[str, int]]:
    selected = comparison.people.loc[comparison.people["_id"] == person_id]
    if len(selected) != 1:
        raise ValueError("La persona seleccionada no tiene una comparación única.")
    row = selected.iloc[0]
    evolution: list[dict] = []
    improved = worsened = unchanged = 0
    for indicator in comparison.indicators:
        entry_score = int(row[f"score::{indicator.key}_entry"])
        exit_score = int(row[f"score::{indicator.key}_exit"])
        if exit_score > entry_score:
            change = "Mejora"
            improved += 1
        elif exit_score < entry_score:
            change = "Empeora"
            worsened += 1
        else:
            change = "Sin alterar"
            unchanged += 1
        evolution.append(
            {
                "number": indicator.number,
                "dimension": indicator.dimension,
                "label": indicator.label,
                "entry": entry_score,
                "exit": exit_score,
                "change": change,
            }
        )
    metrics = {
        "improved": improved,
        "worsened": worsened,
        "unchanged": unchanged,
        "net": improved - worsened,
    }
    return evolution, metrics
