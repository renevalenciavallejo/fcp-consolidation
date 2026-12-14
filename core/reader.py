"""Lectura de archivos de Excel y validación estricta de su estructura.

Las celdas se leen con openpyxl tal como están guardadas en Excel (texto,
número o fecha), sin dejar que pandas adivine tipos. Así no se pierden ceros a
la izquierda ni se confunden formatos; la conversión explícita la hacen las
funciones de core/cleaning.py.

Las entradas con `fast_read` se leen con python-calamine, unas diez veces más
rápido en archivos grandes (como el AP Voucher), pero sin la apariencia de la hoja.
"""

import re
import zipfile
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from python_calamine import CalamineWorkbook

from core.audit import is_empty
from core.cleaning import clean_text
from core.settings import SOURCE_FILE, SOURCE_ROW
from core.stage import HEADER_AUTO, InputSpec
from core.writer import SheetStyle, capture_style


# Cantidad de filas iniciales en las que se buscan los encabezados: los de una entrada con
# header_row "auto" y, en las demás, los corridos de lugar (para explicar el error).
HEADER_SEARCH_ROWS = 30


@dataclass
class WorkbookFile:
    """Libro completo de una entrada con `workbook`: su nombre y el libro de openpyxl, con los
    valores que muestra Excel (no las fórmulas) y el formato de cada pestaña."""

    file_name: str
    workbook: Any


@dataclass
class ReadResult:
    """Resultado de leer un archivo: los datos (si la estructura es válida) y los problemas."""

    file_name: str
    data: pd.DataFrame | None
    problems: list[str]
    # Filas anteriores a los encabezados (títulos del reporte): (fila en Excel, contenido por columna).
    # No son registros; el ejecutor las registra como eliminadas para que el log las muestre.
    title_rows: list[tuple[int, dict]] = field(default_factory=list)
    # False si el archivo no se pudo abrir como .xlsx (regla EST-001).
    opened: bool = True
    # Apariencia de la hoja (nombre, encabezados, fuentes, anchos), para repetirla en la salida.
    style: SheetStyle | None = None
    # Libro completo, en las entradas con `workbook` (solo al procesar).
    workbook: WorkbookFile | None = None
    # Fila de encabezados usada (la encontrada si la entrada la busca: header_row "auto").
    header_row: int | None = None

    @property
    def rows(self) -> int:
        return 0 if self.data is None else len(self.data)


def file_name(file: Any) -> str:
    """Nombre del archivo, ya sea una ruta, un archivo cargado en Streamlit o un BytesIO."""
    if isinstance(file, (str, Path)):
        return Path(file).name
    return Path(getattr(file, "name", "archivo.xlsx")).name


def read_file(file: Any, spec: InputSpec, open_workbook: bool = True) -> ReadResult:
    """Lee un archivo de una entrada y valida su estructura.

    Si hay algún problema de estructura, `data` es None y `problems` explica qué
    falta o sobra. El archivo original solo se lee, nunca se modifica.
    En una entrada con `workbook`, abre el libro completo y lo deja en `workbook`; con
    `open_workbook=False` (validación al cargar) solo verifica que abra, que es más rápido.
    """
    name = file_name(file)
    if spec.workbook and open_workbook:
        try:
            workbook = load_values_workbook(file)
        except Exception:
            return ReadResult(
                name, None, [f"[EST-001] {name}: no se pudo abrir. Verifique que sea un archivo .xlsx válido."],
                opened=False,
            )
        return ReadResult(name, None, [], workbook=WorkbookFile(name, workbook))
    try:
        workbook = _open_workbook(file, spec)
    except Exception:
        return ReadResult(
            name, None, [f"[EST-001] {name}: no se pudo abrir. Verifique que sea un archivo .xlsx válido."],
            opened=False,
        )

    if spec.sheet is None:
        # Sin nombre configurado se usa la primera hoja: el nombre puede variar entre exportaciones.
        sheet_name = _sheet_names(workbook)[0]
    elif spec.sheet in _sheet_names(workbook):
        sheet_name = spec.sheet
    else:
        sheets = ", ".join(_sheet_names(workbook))
        return ReadResult(
            name, None, [f"[EST-002] {name}: no tiene la hoja '{spec.sheet}'. Hojas encontradas: {sheets}."]
        )

    if spec.columns is None:
        # Estructura todavía sin especificar: basta con que el archivo abra como .xlsx.
        workbook.close()
        return ReadResult(name, None, [])

    rows, worksheet = _sheet_rows(workbook, sheet_name)

    if spec.header_row == HEADER_AUTO:
        header_row = _row_with_all_columns(rows, spec)
        if header_row is None:
            return ReadResult(name, None, [
                f"[EST-003] {name}: no se encontró en las primeras {HEADER_SEARCH_ROWS} filas de la hoja "
                f"'{sheet_name}' una fila con todas las columnas {_quote(list(spec.columns))}."
            ])
    else:
        header_row = spec.header_row
    header = rows[header_row - 1] if len(rows) >= header_row else ()
    data_rows = _trim_trailing_empty(rows[header_row:])
    width = max([len(header), *(len(r) for r in data_rows)], default=0)

    problems: list[str] = []
    positions: dict[str, int] = {}
    for position in range(width):
        title = header[position] if position < len(header) else None
        title = clean_text(str(title)) if title is not None else ""
        if title == "":
            if not spec.ignore_unnamed_columns and any(
                position < len(r) and not _empty_cell(r[position]) for r in data_rows
            ):
                letter = get_column_letter(position + 1)
                problems.append(f"[EST-006] {name}: la columna {letter} tiene datos pero no tiene encabezado.")
            continue
        if title in positions:
            # Una columna que la etapa no usa puede repetirse cuando se aceptan columnas adicionales:
            # se conserva la primera y su copia no se lee.
            if spec.allow_extra_columns and title not in spec.columns:
                continue
            problems.append(f"[EST-005] {name}: el encabezado '{title}' está repetido.")
            continue
        positions[title] = position

    missing = [c for c in spec.columns if c not in positions]
    found_row = _find_header_row(rows, spec) if missing else None
    if found_row is not None:
        # Si los encabezados están en otra fila, los demás problemas serían ruido.
        return ReadResult(name, None, [
            f"[EST-003] {name}: los encabezados están en la fila {found_row} de la hoja '{sheet_name}', "
            f"pero se esperaban en la fila {header_row}. Verifique que no se hayan agregado "
            "o eliminado filas al inicio del archivo."
        ])
    if missing:
        problems.append(
            f"[EST-003] {name}: faltan las columnas {_quote(missing)} "
            f"en la fila {header_row} de la hoja '{sheet_name}'."
        )
    extra = [c for c in positions if c not in spec.columns]
    if extra and not spec.allow_extra_columns:
        problems.append(f"[EST-004] {name}: tiene columnas que no se esperaban: {_quote(extra)}.")

    if not problems and spec.check_column_order:
        problems += _check_order(name, list(positions), list(spec.columns))

    if problems:
        return ReadResult(name, None, problems)

    # La hoja sigue disponible después de cerrar el libro (no se abrió en modo solo lectura).
    # Con la lectura rápida no hay hoja de openpyxl ni apariencia que repetir.
    style = capture_style(worksheet, header_row, positions) if worksheet is not None else None
    columns = list(positions)
    records = []
    for offset, row in enumerate(data_rows):
        record = [row[positions[c]] if positions[c] < len(row) else None for c in columns]
        # Fila real en Excel: la que el usuario puede buscar en su archivo.
        records.append([*record, name, header_row + 1 + offset])
    data = pd.DataFrame(records, columns=[*columns, SOURCE_FILE, SOURCE_ROW], dtype=object)
    return ReadResult(
        name, data, [], _title_rows(rows[: header_row - 1], header), style=style, header_row=header_row
    )


def combine(results: list[ReadResult], spec: InputSpec) -> pd.DataFrame:
    """Une en un solo DataFrame los archivos de una entrada que tienen la misma estructura."""
    frames = [r.data for r in results if r.data is not None]
    if not frames:
        return pd.DataFrame(columns=[*(spec.columns or {}), SOURCE_FILE, SOURCE_ROW], dtype=object)
    return pd.concat(frames, ignore_index=True)


def _title_rows(rows: list[tuple], header: tuple) -> list[tuple[int, dict]]:
    """Contenido de las filas de título, en la columna de Excel donde está cada valor.

    Se usa el nombre del encabezado de esa columna para que en la hoja Acciones
    cada valor aparezca bajo la misma columna que tiene en el archivo original.
    """
    result = []
    for number, row in enumerate(rows, start=1):
        content = {}
        for position, value in enumerate(row):
            title = header[position] if position < len(header) else None
            column = clean_text(str(title)) if title is not None else ""
            if column == "":
                if _empty_cell(value):
                    continue
                column = f"Columna {get_column_letter(position + 1)}"
            content[column] = value
        result.append((number, content))
    return result


def _check_order(name: str, found: list[str], expected: list[str]) -> list[str]:
    """Compara el orden de las columnas esperadas con el del archivo. Regla EST-008.

    Se informa la primera posición distinta, que es la que el usuario debe revisar.
    """
    found = [c for c in found if c in expected]  # Las columnas adicionales permitidas no cuentan
    for position, (got, wanted) in enumerate(zip(found, expected), start=1):
        if got != wanted:
            return [
                f"[EST-008] {name}: las columnas no están en el orden esperado. "
                f"En la posición {position} se esperaba '{wanted}' y se encontró '{got}'."
            ]
    return []


def _row_with_all_columns(rows: list[tuple], spec: InputSpec) -> int | None:
    """Primera de las primeras filas que tiene todas las columnas declaradas (header_row "auto").

    Sirve para archivos cuyos encabezados cambian de fila según cómo se exporten (el AP
    Voucher los trae en la fila 1, 8 o 20). Exigir todas las columnas evita confundir una
    fila de título con la de encabezados.
    """
    expected = set(spec.columns)
    for number, row in enumerate(rows[:HEADER_SEARCH_ROWS], start=1):
        if expected <= {clean_text(str(v)) for v in row if v is not None}:
            return number
    return None


def _find_header_row(rows: list[tuple], spec: InputSpec) -> int | None:
    """Busca en las primeras filas una que tenga la mayoría de los encabezados esperados.

    Sirve para explicar al usuario un error común: filas de título agregadas o
    borradas al inicio, que corren los encabezados de lugar.
    """
    expected = set(spec.columns)
    best_row, best_count = None, len(expected) // 2
    for number, row in enumerate(rows[:HEADER_SEARCH_ROWS], start=1):
        names = {clean_text(str(v)) for v in row if v is not None}
        count = len(expected & names)
        if count > best_count:
            best_row, best_count = number, count
    return best_row if best_row != spec.header_row else None


def _as_source(file: Any) -> Any:
    """Devuelve algo que openpyxl pueda abrir, empezando siempre desde el inicio del archivo."""
    if isinstance(file, (str, Path)):
        return Path(file)
    if hasattr(file, "seek"):
        file.seek(0)
    if hasattr(file, "getvalue"):
        return BytesIO(file.getvalue())
    return file


def load_values_workbook(file: Any) -> Any:
    """Abre un libro con openpyxl, con los valores que muestra Excel y el formato de cada celda.

    Antes de abrirlo se le quitan las tablas dinámicas: openpyxl lee completos sus datos
    guardados (en los globales de la Etapa 5, unos 22 MB de una pestaña que ya no existe) y
    un libro de 3 MB tardaba más de dos minutos en abrir; sin ellas, menos de cinco segundos.
    Se trabaja sobre una copia en memoria: el archivo original no se modifica.
    """
    return load_workbook(_without_pivot_tables(_as_source(file)), data_only=True)


# Partes de un .xlsx que pertenecen a las tablas dinámicas y sus referencias a ellas.
PIVOT_FOLDERS = ("xl/pivotCache/", "xl/pivotTables/")
PIVOT_CACHES = re.compile(rb"<pivotCaches>.*?</pivotCaches>", re.DOTALL)
PIVOT_RELATION = re.compile(rb"<Relationship [^>]*pivot[^>]*/>", re.IGNORECASE)
PIVOT_CONTENT_TYPE = re.compile(rb"<Override [^>]*pivot[^>]*/>", re.IGNORECASE)


def _without_pivot_tables(source: Any) -> BytesIO:
    """Copia en memoria del .xlsx sin las tablas dinámicas (ver load_values_workbook)."""
    output = BytesIO()
    with zipfile.ZipFile(source) as original, zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as copy:
        for item in original.infolist():
            if item.filename.startswith(PIVOT_FOLDERS):
                continue
            content = original.read(item.filename)
            if item.filename == "xl/workbook.xml":
                content = PIVOT_CACHES.sub(b"", content)
            elif item.filename.endswith(".rels"):
                content = PIVOT_RELATION.sub(b"", content)
            elif item.filename == "[Content_Types].xml":
                content = PIVOT_CONTENT_TYPE.sub(b"", content)
            copy.writestr(item, content)
    output.seek(0)
    return output


def _open_workbook(file: Any, spec: InputSpec) -> Any:
    """Abre el libro con openpyxl o, si la entrada usa lectura rápida, con python-calamine."""
    if spec.fast_read:
        return CalamineWorkbook.from_object(_as_source(file))
    return load_workbook(_as_source(file), data_only=True)


def _sheet_names(workbook: Any) -> list[str]:
    if isinstance(workbook, CalamineWorkbook):
        return workbook.sheet_names
    return workbook.sheetnames


def _sheet_rows(workbook: Any, sheet_name: str) -> tuple[list[tuple], Any]:
    """Filas de la hoja desde la A1 y la hoja de openpyxl (None con la lectura rápida).

    python-calamine entrega las celdas vacías como "" (aquí quedan en None, como con
    openpyxl), los números siempre como decimales (7 -> 7.0) y las fechas sin hora como
    fecha. Por defecto se salta las filas y columnas vacías del inicio: se le pide que no
    lo haga para que cada fila conserve su número real en Excel.
    """
    if isinstance(workbook, CalamineWorkbook):
        sheet = workbook.get_sheet_by_name(sheet_name)
        rows = [tuple(None if value == "" else value for value in row) for row in sheet.to_python(skip_empty_area=False)]
        workbook.close()
        return rows, None
    worksheet = workbook[sheet_name]
    rows = list(worksheet.iter_rows(min_row=1, min_col=1, values_only=True))
    workbook.close()
    return rows, worksheet


def _empty_cell(value: Any) -> bool:
    return is_empty(value) or (isinstance(value, str) and clean_text(value) == "")


def _trim_trailing_empty(rows: list[tuple]) -> list[tuple]:
    """Quita las filas vacías del final de la hoja.

    Excel a veces reporta filas con formato pero sin datos después del último
    registro; no son registros y no deben aparecer como eliminados.
    """
    end = len(rows)
    while end > 0 and all(_empty_cell(v) for v in rows[end - 1]):
        end -= 1
    return rows[:end]


def _quote(names: list[str]) -> str:
    return ", ".join(f"'{n}'" for n in names)
