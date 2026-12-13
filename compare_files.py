# /// script
# requires-python = ">=3.12"
# dependencies = ["openpyxl", "python-calamine"]
# ///
"""Compara los valores de dos archivos de Excel e indica la ubicación exacta de cada diferencia.

Ejemplo, desde la carpeta donde está este archivo:
    uv run compare_files.py "Originales/PPO ADR.xlsx" "Nuevos/PPO ADR.xlsx"

Funciona en cualquier carpeta, aunque no sea la de la herramienta: no usa el resto del proyecto
y uv instala solo las librerías que declara al inicio (openpyxl y python-calamine). Por eso se
ejecuta con «uv run compare_files.py» y no con «uv run python compare_files.py», que no las lee.

Solo compara valores: no tiene en cuenta colores, fuentes, bordes ni formatos de número. Los
dos archivos solo se leen. Muestra las diferencias en pantalla y las guarda todas en un Excel
en la carpeta output/, junto a este archivo.

Cómo compara:
- Hojas: se emparejan por su nombre, sin distinguir mayúsculas, tildes ni espacios. Si una hoja
  cambió de nombre, se indica con --sheet "Nombre original=Nombre nuevo".
- Filas: si en un archivo falta o sobra una fila, se informa esa fila y las siguientes se
  comparan con la que les corresponde. Con --by-position se compara A1 con A1, A2 con A2, etc.
- Columnas: siempre por su posición (la A con la A, la B con la B).

Termina con código 0 (sin diferencias), 1 (con diferencias) o 2 (no se pudo comparar).
"""

import argparse
import posixpath
import re
import sys
import traceback
import unicodedata
import zipfile
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from difflib import SequenceMatcher, get_close_matches
from pathlib import Path
from typing import Any
from xml.etree import ElementTree

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.datetime import to_excel
from python_calamine import CalamineWorkbook, SheetTypeEnum

# Carpeta donde se guarda el detalle de las diferencias: output/, junto a este archivo.
OUTPUT_DIR = Path(__file__).resolve().parent / "output"

# Archivo donde queda el detalle técnico de un error inesperado, junto a este archivo.
ERROR_LOG_FILE = Path(__file__).resolve().parent / "compare_files_errores.log"

# Caracteres invisibles y espacios especiales, que no cambian cómo se ve un texto.
INVISIBLE_CHARS = re.compile("[\u200b\u200c\u200d\u2060\ufeff\xad]")
SPACE_CHARS = re.compile("[\\s\xa0\u2007\u202f]+")

# Ancho máximo de una columna en el Excel de diferencias.
MAX_REPORT_WIDTH = 60

# Diferencia que se ignora siempre: no es un cambio, es la imprecisión con la que Excel guarda
# los decimales. La segunda es proporcional al valor (en 1 billón, un centavo).
DECIMAL_NOISE = 1e-6
RELATIVE_NOISE = 1e-14

# Diferencias que se muestran en pantalla (en el Excel quedan todas).
MAX_PRINTED = 100

# Límite de combinaciones de filas que se prueban al buscar cuál corresponde a cuál en un bloque
# que cambió. Por encima se emparejan en orden, para no tardar minutos.
MAX_ROW_COMBINATIONS = 250_000

# Hasta esta cantidad de filas la alineación es exacta; por encima, difflib usa su modo rápido.
EXACT_ALIGNMENT_ROWS = 2_000

# Parecido mínimo (de 0 a 1) para emparejar hojas con un error de digitación en el nombre.
SIMILAR_SHEET_NAME = 0.85

# Cantidad de caracteres de un valor que se muestran en pantalla.
MAX_VALUE_LENGTH = 60

# Celdas en el XML de una hoja: las que tienen un error de Excel (#N/D, #¡REF!) y las que tienen
# una fórmula sin resultado guardado (las que tienen t="str" dan un texto vacío y son válidas).
ERROR_CELL = re.compile(
    rb'<c r="([A-Z]+)(\d+)"[^>]* t="e"[^>]*>(?:<f[^>]*/>|<f[^>]*>[^<]*</f>)?<v>([^<]+)</v>'
)
EMPTY_FORMULA_CELL = re.compile(
    rb'<c r="([A-Z]+)(\d+)"(?![^>]* t="str")[^>]*>(?:<f[^>]*/>|<f[^>]*>[^<]*</f>)(?:<v\s*/>|<v></v>|</c>)'
)
XML_CHUNK_SIZE = 8 * 1024 * 1024

# Una fila: {número de columna: valor}, solo con las celdas que tienen valor.
Row = dict[int, Any]


class CompareError(Exception):
    """Problema que impide comparar, con un mensaje claro para el usuario."""


@dataclass
class SheetValues:
    """Valores de una hoja y cantidad de fórmulas sin resultado guardado."""

    rows: list[Row]
    empty_formulas: int = 0


@dataclass
class Difference:
    """Una diferencia y su ubicación en cada archivo (vacía en el archivo donde no existe)."""

    kind: str
    original_sheet: str = ""
    original_cell: str = ""
    new_sheet: str = ""
    new_cell: str = ""
    original_value: Any = None
    new_value: Any = None


def comparable_text(value: Any) -> str:
    """Texto sin espacios sobrantes, sin tildes y en minúsculas, solo para comparar.

    Es la misma comparación de core.cleaning; se repite aquí para que el script funcione solo.
    """
    text = SPACE_CHARS.sub(" ", INVISIBLE_CHARS.sub("", str(value))).strip()
    text = unicodedata.normalize("NFKD", text)
    return "".join(c for c in text if not unicodedata.combining(c)).casefold()


# --- Lectura -------------------------------------------------------------------------------


def read_values(path: Path) -> dict[str, SheetValues]:
    """Lee los valores de todas las hojas. Las hojas que solo son un gráfico se omiten."""
    if not path.is_file():
        raise CompareError(f"No se encontró el archivo: {path}")
    if path.suffix.lower() != ".xlsx":
        raise CompareError(f"El archivo debe ser .xlsx: {path}")
    try:
        workbook = CalamineWorkbook.from_path(str(path))
        with zipfile.ZipFile(path) as package:
            locations = _sheet_locations(package)
            sheets = {}
            for metadata in workbook.sheets_metadata:
                if metadata.typ == SheetTypeEnum.WorkSheet:
                    sheet = workbook.get_sheet_by_name(metadata.name)
                    sheets[metadata.name] = _read_sheet(sheet, package, locations[metadata.name])
    except PermissionError as error:
        raise CompareError(f"No se pudo leer {path.name}. Si está abierto en Excel, ciérrelo.") from error
    except Exception as error:
        raise CompareError(f"No se pudo abrir {path.name}. Puede estar dañado o tener contraseña.") from error
    return sheets


def _read_sheet(sheet: Any, package: zipfile.ZipFile, location: str) -> SheetValues:
    rows = [
        {column: value for column, value in enumerate(values, start=1) if not _is_blank(value)}
        for values in sheet.to_python(skip_empty_area=False)
    ]
    # python-calamine entrega los errores de Excel como celdas vacías: se toman del XML para no
    # dar por iguales un #N/D y una celda vacía.
    errors, empty_formulas = _scan_xml(package, location)
    for (row, column), value in errors.items():
        while len(rows) < row:
            rows.append({})
        rows[row - 1][column] = value
    _drop_covered_cells(rows, sheet.merged_cell_ranges or [])
    while rows and not rows[-1]:
        rows.pop()
    return SheetValues(rows, empty_formulas)


def _is_blank(value: Any) -> bool:
    """Una celda con solo espacios se ve vacía, así que se toma como vacía."""
    return value is None or (isinstance(value, str) and not value.strip())


def _drop_covered_cells(rows: list[Row], merged_ranges: list) -> None:
    """Quita los valores tapados por una celda combinada: Excel solo muestra el de la primera."""
    for (first_row, first_column), (last_row, last_column) in merged_ranges:  # Cuentan desde 0
        for index in range(first_row, min(last_row + 1, len(rows))):
            for column in list(rows[index]):
                is_first = index == first_row and column == first_column + 1
                if first_column < column <= last_column + 1 and not is_first:
                    del rows[index][column]


def _sheet_locations(package: zipfile.ZipFile) -> dict[str, str]:
    """Ruta, dentro del .xlsx, del XML de cada hoja."""
    relations = ElementTree.fromstring(package.read("xl/_rels/workbook.xml.rels"))
    targets = {relation.get("Id"): relation.get("Target") for relation in relations}
    locations = {}
    for element in ElementTree.fromstring(package.read("xl/workbook.xml")).iter():
        if element.tag.endswith("}sheet"):
            relation_id = next(value for key, value in element.items() if key.endswith("}id"))
            # Una ruta que empieza con «/» parte de la raíz; las demás, de la carpeta xl.
            locations[element.get("name")] = posixpath.normpath(posixpath.join("/xl", targets[relation_id]))[1:]
    return locations


def _scan_xml(package: zipfile.ZipFile, location: str) -> tuple[dict[tuple[int, int], str], int]:
    """Busca en el XML los errores de Excel y cuenta las fórmulas sin resultado.

    Se lee por partes, cortando al final de una fila, porque una hoja puede ocupar cientos de MB.
    """
    errors: dict[tuple[int, int], str] = {}
    empty_formulas = 0
    pending = b""
    with package.open(location) as file:
        while True:
            chunk = file.read(XML_CHUNK_SIZE)
            pending += chunk
            cut = pending.rfind(b"</row>") + len(b"</row>") if chunk else len(pending)
            if chunk and cut < len(b"</row>"):
                continue
            part, pending = pending[:cut], pending[cut:]
            for letters, row, value in ERROR_CELL.findall(part):
                errors[int(row), column_index_from_string(letters.decode())] = value.decode()
            empty_formulas += len(EMPTY_FORMULA_CELL.findall(part))
            if not chunk:
                return errors, empty_formulas


# --- Comparación ---------------------------------------------------------------------------


def compare_files(
    original: Path,
    new: Path,
    tolerance: float = 0.0,
    sheet_pairs: dict[str, str] | None = None,
    by_position: bool = False,
) -> tuple[list[Difference], list[str]]:
    """Compara los dos archivos. Devuelve las diferencias y los avisos para el usuario."""
    original_sheets, new_sheets = read_values(Path(original)), read_values(Path(new))
    pairs = match_sheets(list(original_sheets), list(new_sheets), sheet_pairs or {})

    notices = []
    for title, sheets in (("original", original_sheets), ("nuevo", new_sheets)):
        for name, sheet in sheets.items():
            if sheet.empty_formulas:
                notices.append(
                    f"La hoja «{name}» del {title} tiene {sheet.empty_formulas} fórmulas sin resultado "
                    "guardado, que se leen como vacías. Abra el archivo en Excel, guárdelo y compare de nuevo."
                )

    differences = []
    for original_name, new_name in pairs:
        if new_name is None:
            differences.append(Difference("Hoja que falta en el nuevo", original_sheet=original_name))
        elif original_name is None:
            differences.append(Difference("Hoja que solo está en el nuevo", new_sheet=new_name))
        else:
            if original_name != new_name:
                notices.append(f"La hoja «{original_name}» se comparó con «{new_name}».")
            found = compare_rows(
                original_sheets[original_name].rows, new_sheets[new_name].rows, tolerance, by_position
            )
            for difference in found:
                difference.original_sheet, difference.new_sheet = original_name, new_name
            differences.extend(found)
    return differences, notices


def match_sheets(
    original: list[str], new: list[str], sheet_pairs: dict[str, str]
) -> list[tuple[str | None, str | None]]:
    """Empareja las hojas. Las que no tienen pareja quedan con None en el otro archivo."""
    for name, names, title in [(a, original, "original") for a in sheet_pairs] + [
        (b, new, "nuevo") for b in sheet_pairs.values()
    ]:
        if name not in names:
            raise CompareError(f"La hoja «{name}» no existe en el archivo {title}. Hojas: {', '.join(names)}.")
    if len(set(sheet_pairs.values())) < len(sheet_pairs):
        raise CompareError("Una hoja del archivo nuevo está en más de un --sheet.")

    matches = dict(sheet_pairs)
    # Primero el nombre exacto, luego sin espacios, mayúsculas ni tildes («PPO 2022-2026» y
    # «PPO 2022 - 2026») y al final los nombres con un error de digitación («Dealle PPO»).
    for find in (_same_name, _equivalent_name, _similar_name):
        for name in original:
            if name not in matches:
                found = find(name, [n for n in new if n not in matches.values()])
                if found:
                    matches[name] = found
    return [(name, matches.get(name)) for name in original] + [
        (None, name) for name in new if name not in matches.values()
    ]


def _same_name(name: str, candidates: list[str]) -> str | None:
    return name if name in candidates else None


def _sheet_key(name: str) -> str:
    return comparable_text(name).replace(" ", "")


def _equivalent_name(name: str, candidates: list[str]) -> str | None:
    return next((c for c in candidates if _sheet_key(c) == _sheet_key(name)), None)


def _similar_name(name: str, candidates: list[str]) -> str | None:
    """Los números deben ser iguales: «POA 2019» y «POA 2020» se parecen, pero son otra hoja."""
    digits = re.findall(r"\d+", name)
    keys = {_sheet_key(c): c for c in candidates if re.findall(r"\d+", c) == digits}
    close = get_close_matches(_sheet_key(name), list(keys), n=1, cutoff=SIMILAR_SHEET_NAME)
    return keys[close[0]] if close else None


def compare_rows(original: list[Row], new: list[Row], tolerance: float, by_position: bool) -> list[Difference]:
    """Compara celda por celda las filas que se corresponden en dos hojas."""
    if by_position:
        pairs = [(i, i) for i in range(max(len(original), len(new)))]
    else:
        pairs = align_rows(original, new)

    differences = []
    for i, j in pairs:
        if j is None or i is None:
            row = original[i] if j is None else new[j]
            if not row:
                continue  # Una fila vacía de más no cambia ningún valor.
            cells = f"{get_column_letter(min(row))}{(i if j is None else j) + 1}:" \
                    f"{get_column_letter(max(row))}{(i if j is None else j) + 1}"
            content = " | ".join(_shown(row[column]) for column in sorted(row))
            if j is None:
                differences.append(
                    Difference("Fila que falta en el nuevo", original_cell=cells, original_value=content)
                )
            else:
                differences.append(Difference("Fila que solo está en el nuevo", new_cell=cells, new_value=content))
            continue
        original_row = original[i] if i < len(original) else {}
        new_row = new[j] if j < len(new) else {}
        for column in sorted(original_row.keys() | new_row.keys()):
            before, after = original_row.get(column), new_row.get(column)
            kind = difference_kind(before, after, tolerance)
            if kind:
                letter = get_column_letter(column)
                differences.append(
                    Difference(
                        kind,
                        original_cell=f"{letter}{i + 1}",
                        new_cell=f"{letter}{j + 1}",
                        original_value=before,
                        new_value=after,
                    )
                )
    return differences


def difference_kind(before: Any, after: Any, tolerance: float = 0.0) -> str | None:
    """Tipo de diferencia entre dos valores, o None si son iguales."""
    if before is None and after is None:
        return None
    if after is None:
        return "Valor que falta en el nuevo"
    if before is None:
        return "Valor que solo está en el nuevo"
    first, second = _as_number(before), _as_number(after)
    if first is not None and second is not None:
        allowed = max(tolerance, DECIMAL_NOISE, RELATIVE_NOISE * max(abs(first), abs(second)))
        return None if abs(first - second) <= allowed else "Número o fecha distinto"
    if type(before) is type(after):
        if before == after:
            return None
        if isinstance(before, str) and comparable_text(before) == comparable_text(after):
            return "Solo cambian espacios, mayúsculas o tildes"
        return "Texto distinto" if isinstance(before, str) else "Valor distinto"
    return "Tipo de dato distinto"


def _as_number(value: Any) -> float | None:
    """Excel guarda las fechas como números y solo el formato las muestra como fecha. Se comparan
    como número para que un cambio de formato no aparezca como una diferencia de valor."""
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, (datetime, date, time, timedelta)):
        return float(to_excel(value))
    return None


# --- Alineación de filas -------------------------------------------------------------------


def align_rows(original: list[Row], new: list[Row]) -> list[tuple[int | None, int | None]]:
    """Indica qué fila del nuevo corresponde a cada fila del original (None si no tiene).

    Las filas se reconocen por sus textos, porque las cifras son lo que más suele cambiar.
    """
    matcher = SequenceMatcher(
        None,
        [_row_key(row) for row in original],
        [_row_key(row) for row in new],
        autojunk=max(len(original), len(new)) > EXACT_ALIGNMENT_ROWS,
    )
    pairs: list[tuple[int | None, int | None]] = []
    for operation, i1, i2, j1, j2 in matcher.get_opcodes():
        if i2 - i1 == j2 - j1:
            pairs.extend(zip(range(i1, i2), range(j1, j2)))
        elif operation == "replace" and (i2 - i1) * (j2 - j1) <= MAX_ROW_COMBINATIONS:
            pairs.extend(_align_block(original, new, range(i1, i2), range(j1, j2)))
        else:
            common = min(i2 - i1, j2 - j1)
            pairs.extend((i1 + k, j1 + k) for k in range(common))
            pairs.extend((i, None) for i in range(i1 + common, i2))
            pairs.extend((None, j) for j in range(j1 + common, j2))
    return pairs


def _row_key(row: Row) -> tuple:
    return tuple((column, comparable_text(value)) for column, value in row.items() if isinstance(value, str))


def _align_block(
    original: list[Row], new: list[Row], rows: range, new_rows: range
) -> list[tuple[int | None, int | None]]:
    """Empareja, sin cambiar el orden, las filas más parecidas de un bloque que cambió.

    best[a][b] es el mayor parecido total posible desde la fila `a` del original y la `b` del
    nuevo hasta el final del bloque. Con esa tabla se recorre el bloque eligiendo lo mejor.
    """
    likeness = [[_likeness(original[i], new[j]) for j in new_rows] for i in rows]
    best = [[0.0] * (len(new_rows) + 1) for _ in range(len(rows) + 1)]
    for a in range(len(rows) - 1, -1, -1):
        for b in range(len(new_rows) - 1, -1, -1):
            best[a][b] = max(best[a + 1][b], best[a][b + 1], best[a + 1][b + 1] + likeness[a][b])

    pairs: list[tuple[int | None, int | None]] = []
    a = b = 0
    while a < len(rows) and b < len(new_rows):
        if likeness[a][b] > 0 and best[a][b] == best[a + 1][b + 1] + likeness[a][b]:
            pairs.append((rows[a], new_rows[b]))
            a, b = a + 1, b + 1
        elif best[a][b] == best[a + 1][b]:
            pairs.append((rows[a], None))
            a += 1
        else:
            pairs.append((None, new_rows[b]))
            b += 1
    pairs.extend((i, None) for i in rows[a:])
    pairs.extend((None, j) for j in new_rows[b:])
    return pairs


def _likeness(first: Row, second: Row) -> float:
    """Proporción de celdas iguales entre dos filas, de 0 a 1."""
    columns = first.keys() | second.keys()
    if not columns:
        return 0.0
    return sum(difference_kind(first.get(c), second.get(c)) is None for c in columns) / len(columns)


# --- Resultados ----------------------------------------------------------------------------


def _shown(value: Any) -> str:
    """Valor como texto, para la pantalla y para el contenido de las filas."""
    if value is None:
        return "(vacía)"
    if isinstance(value, float):
        # Formato colombiano: 1.234.567,89. Se quitan los ceros decimales que sobran.
        text = f"{value:,.6f}".rstrip("0").rstrip(".")
        return text.translate(str.maketrans(",.", ".,"))
    if isinstance(value, (datetime, date)):
        return value.strftime("%d/%m/%Y")
    return " ".join(str(value).split())


def _short(value: Any) -> str:
    text = _shown(value)
    return text if len(text) <= MAX_VALUE_LENGTH else text[: MAX_VALUE_LENGTH - 1] + "…"


def print_differences(differences: list[Difference], limit: int) -> None:
    """Muestra las diferencias agrupadas por hoja, con su celda en cada archivo."""
    current = None
    for difference in differences[:limit]:
        sheet = difference.original_sheet or difference.new_sheet
        if sheet != current:
            print(f"\nHoja «{sheet}»")
            current = sheet
        before, after = difference.original_cell, difference.new_cell
        if not before and not after:
            print(f"  {difference.kind}")
        elif not before or not after:
            value = difference.original_value if before else difference.new_value
            print(f"  {before or after}  {difference.kind}: {_short(value)}")
        else:
            cell = before if before == after else f"{before} (en el nuevo, {after})"
            values = f"{_short(difference.original_value)} → {_short(difference.new_value)}"
            print(f"  {cell}  {difference.kind}: {values}")
    if len(differences) > limit:
        print(f"\n… y {len(differences) - limit} más, en el archivo de Excel.")


def save_report(differences: list[Difference], path: Path) -> None:
    """Guarda todas las diferencias en un Excel, una por fila."""
    headers = [
        "Hoja original", "Celda original", "Hoja nuevo", "Celda nuevo",
        "Diferencia", "Valor original", "Valor nuevo",
    ]
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Diferencias"
    sheet.append(headers)
    for d in differences:
        values = [d.original_sheet, d.original_cell, d.new_sheet, d.new_cell, d.kind, d.original_value, d.new_value]
        sheet.append([ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v for v in values])
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            # Un texto que empieza con «=» debe quedar como texto, no convertirse en una fórmula.
            if cell.data_type == "f":
                cell.data_type = "s"
            if isinstance(cell.value, (datetime, date)):
                cell.number_format = "dd/mm/yyyy"
    for column, header in enumerate(headers, start=1):
        longest = max([len(header)] + [len(_shown(c.value)) for (c,) in sheet.iter_rows(
            min_row=2, max_row=min(sheet.max_row, 1000), min_col=column, max_col=column)])
        sheet.column_dimensions[get_column_letter(column)].width = min(longest + 2, MAX_REPORT_WIDTH)
    sheet.auto_filter.ref = sheet.dimensions
    sheet.freeze_panes = "A2"
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def default_report_path(new: Path) -> Path:
    """Ruta en output/ que no existe todavía, para no sobrescribir una comparación anterior."""
    path = OUTPUT_DIR / f"{new.stem}_diferencias.xlsx"
    number = 0
    while path.exists():
        number += 1
        path = OUTPUT_DIR / f"{new.stem}_diferencias_{number}.xlsx"
    return path


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Compara los valores de dos archivos de Excel, sin los estilos.")
    parser.add_argument("original", type=Path, help="Archivo original (.xlsx)")
    parser.add_argument("new", type=Path, metavar="nuevo", help="Archivo que se compara con el original (.xlsx)")
    parser.add_argument(
        "--tolerance", type=float, default=0.0, metavar="VALOR",
        help="Diferencia entre números que se ignora, por ejemplo 0.01 (por defecto, ninguna)",
    )
    parser.add_argument(
        "--sheet", action="append", default=[], metavar="ORIGINAL=NUEVO",
        help="Hojas que se comparan entre sí aunque tengan otro nombre. Se puede repetir.",
    )
    parser.add_argument("--by-position", action="store_true", help="Compara la fila 1 con la 1, la 2 con la 2, etc.")
    parser.add_argument(
        "--max", type=int, default=MAX_PRINTED, metavar="N",
        help=f"Diferencias que se muestran en pantalla (por defecto, {MAX_PRINTED})",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    # Algunas consolas de Windows no usan UTF-8: los símbolos que no tienen se muestran como «?».
    sys.stdout.reconfigure(errors="replace")
    parser = build_parser()
    args = parser.parse_args(argv)
    if any("=" not in pair for pair in args.sheet):
        parser.error('--sheet debe tener la forma "Nombre original=Nombre nuevo"')
    if not args.tolerance >= 0 or args.max < 0:
        parser.error("--tolerance y --max no pueden ser negativos")

    try:
        differences, notices = compare_files(
            args.original, args.new, args.tolerance,
            dict(pair.split("=", 1) for pair in args.sheet), args.by_position,
        )
        for notice in notices:
            print(f"Aviso: {notice}")
        if not differences:
            print("Sin diferencias de valores.")
            return 0
        print_differences(differences, args.max)
        report = default_report_path(args.new)
        save_report(differences, report)
        print(f"\nTotal: {len(differences)} diferencias. Detalle completo: {report}")
        return 1
    except CompareError as error:
        print(error)
        return 2
    except Exception as error:
        with ERROR_LOG_FILE.open("a", encoding="utf-8") as log:
            log.write(f"{datetime.now():%Y-%m-%d %H:%M:%S}\n{traceback.format_exc()}\n")
        print(f"Ocurrió un error inesperado ({error}). El detalle quedó en {ERROR_LOG_FILE}.")
        return 2


if __name__ == "__main__":
    sys.exit(main())
