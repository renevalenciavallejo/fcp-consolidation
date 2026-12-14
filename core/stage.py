"""Lectura del contrato de una etapa.

Las etapas declaran sus entradas como diccionarios (solo datos) en su config.py.
Aquí se convierten a una estructura fija para que el resto del núcleo no tenga
que adivinar llaves ni valores por defecto.
"""

import re
from dataclasses import dataclass
from datetime import date
from types import ModuleType

from core.rules import COMMON_RULES, STRUCTURE_RULES
from core.settings import MONTH_NAMES

# Tipos de columna permitidos en la configuración de una entrada.
COLUMN_TYPES = ("text", "code", "number", "currency", "date")

# Valor de header_row para buscar la fila de encabezados en lugar de exigir una fija: la primera
# de las primeras filas (HEADER_SEARCH_ROWS en core/reader.py) con todas las columnas declaradas.
HEADER_AUTO = "auto"


@dataclass
class InputSpec:
    """Descripción de una entrada de la etapa (ver config.INPUTS)."""

    key: str
    label: str
    multiple: bool
    required: bool
    sheet: str | None              # None = primera hoja del archivo, sin importar su nombre
    header_row: int | str          # Fila de encabezados (1 = primera) o HEADER_AUTO para buscarla
    # None = estructura todavía sin especificar: solo se verifica que el archivo abra como .xlsx.
    columns: dict[str, str] | None
    allow_extra_columns: bool = False
    # Las columnas sin encabezado se ignoran aunque tengan datos (cálculos auxiliares del usuario
    # al final de la hoja); sin esta opción detienen el proceso (EST-006).
    ignore_unnamed_columns: bool = False
    check_column_order: bool = False
    # Entrada con un archivo por cada fecha distinta de otra entrada: (entrada, columna).
    per_date: tuple[str, str] | None = None
    # Texto que debe contener el nombre del archivo (por ejemplo «E01_procesado»). Si no lo tiene, solo se advierte.
    name_contains: str | None = None
    # Lectura rápida (python-calamine) para archivos de apoyo muy grandes: solo valores, sin la
    # apariencia de la hoja, así que no sirve para la entrada que da forma al archivo de salida.
    fast_read: bool = False
    # Archivos esperados en una entrada de varios archivos, cada uno reconocido por su nombre:
    # {nombre que ve el usuario: expresión regular que se busca en el nombre del archivo}.
    # Debe llegar exactamente un archivo de cada uno (ver core.runner.expected_file_matches).
    expected_files: dict[str, str] | None = None
    # Título de la columna con esos nombres en la tabla de control (por ejemplo «Periodo»).
    expected_files_title: str = "Archivo esperado"
    # La etapa recibe los libros completos (todas las pestañas, con valores y formato) en lugar
    # de una tabla, para copiar pestañas tal como están (Etapa 5). Ver core.reader.WorkbookFile.
    workbook: bool = False


def input_specs(stage: ModuleType) -> list[InputSpec]:
    """Convierte el diccionario INPUTS de la etapa en una lista de InputSpec."""
    specs = []
    for key, data in stage.INPUTS.items():
        per_date = data.get("per_date")
        spec = InputSpec(
            key=key,
            label=data["label"],
            multiple=data.get("multiple", False),
            required=data.get("required", True),
            sheet=data.get("sheet"),
            header_row=data.get("header_row", 1),
            columns=data.get("columns"),
            allow_extra_columns=data.get("allow_extra_columns", False),
            ignore_unnamed_columns=data.get("ignore_unnamed_columns", False),
            check_column_order=data.get("check_column_order", False),
            per_date=(per_date["input"], per_date["column"]) if per_date else None,
            name_contains=data.get("name_contains"),
            fast_read=data.get("fast_read", False),
            expected_files=data.get("expected_files"),
            expected_files_title=data.get("expected_files_title", "Archivo esperado"),
            workbook=data.get("workbook", False),
        )
        if spec.header_row != HEADER_AUTO and not (isinstance(spec.header_row, int) and spec.header_row >= 1):
            raise ValueError(
                f"header_row de la entrada '{key}' debe ser un número de fila (1 o más) o '{HEADER_AUTO}'."
            )
        if spec.header_row == HEADER_AUTO and not spec.columns:
            raise ValueError(f"La entrada '{key}' necesita columns para buscar la fila de encabezados.")
        if per_date and per_date["input"] not in [s.key for s in specs]:
            raise ValueError(
                f"La entrada '{key}' depende de '{per_date['input']}', que debe declararse antes en INPUTS."
            )
        if spec.workbook and spec.columns is not None:
            raise ValueError(f"La entrada '{key}' declara workbook: no puede declarar columnas (columns: None).")
        if spec.expected_files and not spec.multiple:
            raise ValueError(f"La entrada '{key}' declara expected_files: debe aceptar varios archivos (multiple).")
        for name, pattern in (spec.expected_files or {}).items():
            try:
                re.compile(pattern)
            except re.error as error:
                raise ValueError(f"Expresión no válida para '{name}' en la entrada '{key}': {error}") from error
        for column, column_type in (spec.columns or {}).items():
            if column_type not in COLUMN_TYPES:
                raise ValueError(
                    f"Tipo '{column_type}' no válido para la columna '{column}' "
                    f"de la entrada '{key}'. Use uno de: {', '.join(COLUMN_TYPES)}"
                )
        specs.append(spec)
    return specs


@dataclass
class ParameterSpec:
    """Valor que el usuario escribe al procesar, porque cambia con el tiempo (ver config.PARAMETERS)."""

    key: str
    label: str      # Texto que ve el usuario
    default: str    # Valor que se propone si nunca se ha escrito otro
    help: str = ""  # Explicación corta, debajo del campo
    # False: no se guarda el último valor usado; el usuario lo escribe en cada procesamiento.
    remember: bool = True


def parameter_specs(stage: ModuleType) -> list[ParameterSpec]:
    """Convierte el diccionario PARAMETERS de la etapa (opcional) en una lista de ParameterSpec."""
    return [
        ParameterSpec(
            key=key,
            label=data["label"],
            default=data.get("default", ""),
            help=data.get("help", ""),
            remember=data.get("remember", True),
        )
        for key, data in getattr(stage, "PARAMETERS", {}).items()
    ]


def date_label(spec: InputSpec, day: date) -> str:
    """Nombre que ve el usuario para el archivo de una fecha: «Informe de pago del 28 de junio de 2026»."""
    return f"{spec.label} del {day.day} de {MONTH_NAMES[day.month - 1]} de {day.year}"


def stage_rules(stage: ModuleType) -> dict[str, str]:
    """Catálogo completo de reglas que puede usar la etapa (comunes + propias)."""
    return {**COMMON_RULES, **getattr(stage, "RULES", {})}


def applied_rules(stage: ModuleType) -> list[tuple[str, str]]:
    """Reglas que aplica la etapa, en el orden en que se aplican: (código, descripción).

    El orden sale de APPLIED_RULES en el config.py de la etapa, que puede incluir
    reglas comunes (estructura, títulos, conversión). Si la etapa no lo declara,
    se usan sus reglas propias en el orden de RULES. Es lo que el usuario consulta
    en la interfaz y en la hoja Reglas del log.
    """
    catalog = {**STRUCTURE_RULES, **stage_rules(stage)}
    codes = getattr(stage, "APPLIED_RULES", None) or list(getattr(stage, "RULES", {}))
    unknown = [code for code in codes if code not in catalog]
    if unknown:
        raise ValueError(f"APPLIED_RULES de {stage.__name__} usa reglas no declaradas: {', '.join(unknown)}")
    return [(code, catalog[code]) for code in codes]


def stage_prefix(stage: ModuleType) -> str:
    """Prefijo de los archivos generados, por ejemplo 'E01_area_reports'.

    Se toma del nombre de la carpeta de la etapa (stage_NN_<name>) para que no
    haya que repetirlo en la configuración.
    """
    folder = stage.__name__.split(".")[-1]
    match = re.fullmatch(r"stage_(\d+)_(.+)", folder)
    if not match:
        return f"E00_{folder}"
    return f"E{int(match.group(1)):02d}_{match.group(2)}"
