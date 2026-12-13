"""Reglas de la Etapa 5 - Ejecución de los PPO.

Genera un archivo por subcuenta a partir de los 5 archivos globales: cada pestaña de periodo
es la copia de la pestaña de la subcuenta en el archivo global del periodo, y las pestañas que
todavía no tienen fuente se crean vacías (ver ANALISIS_GENERACION_SUBCUENTAS.md).
"""

import re
from copy import copy
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from core.audit import AuditLog
from core.cleaning import comparable_text
from core.reader import WorkbookFile
from core.runner import StageError
from core.settings import MONTH_NAMES
from core.writer import THIN_BORDER, copy_sheet, header_sheet
from stages.stage_05_ppo_execution import config

# Texto de las pestañas creadas vacías en el log; RESULT_NOTICE lo lee para avisar al usuario.
EMPTY_SHEET_TEXT = "Pestaña «{title}» creada vacía en «{file}»: {reason}"
EMPTY_SHEET_PATTERN = re.compile(r"Pestaña «(.+?)» creada vacía en «(.+?)»")
# Texto de una validación distinta de 0 en el log; RESULT_NOTICE lo lee para avisar al usuario.
CONTROL_TEXT = "«{file}» › {title}: validación {cell} sin copiar, da {value} (debería ser 0)"
CONTROL_PATTERN = re.compile(r"«(.+?)» › (.+?): validación \S+ sin copiar, da (.+?) \(debería")


def process(inputs: dict, audit: AuditLog, parameters: dict[str, str]) -> dict[str, Workbook]:
    """Devuelve los archivos de las subcuentas: {nombre del archivo: libro}."""
    global_files: dict[str, WorkbookFile] = inputs["ppo_global"]

    audit.step("Leyendo la fecha de corte en el nombre de los archivos globales")
    cut_off = cut_off_date(global_files, audit)

    audit.step("Leyendo el detalle de compromisos de la pestaña BASE del B2")
    details = detail_records(inputs["b2_budget"], audit)

    outputs = {}
    for subaccount, settings in config.SUBACCOUNTS.items():
        name = f"{settings['prefix']} {subaccount} {cut_off.strftime(config.FILE_DATE_FORMAT)}.xlsx"
        audit.step(f"Generando «{name}»")
        workbook = Workbook()
        workbook.remove(workbook.active)  # Se quita la hoja vacía con que nace el libro
        blank = config.BLANK_CELLS.get(subaccount, {})
        for title, period, source in settings["sheets"]:
            if period is None and source in config.DETAIL_SHEETS and settings.get("base_subaccount"):
                base = settings["base_subaccount"]
                detail_sheet(workbook, title, source, base, details.get(comparable_text(base)), name, audit)
            elif period is None:
                empty_sheet(workbook, title, source, name, audit)
            else:
                period_sheet(
                    workbook, title, global_files[period], period, source, name, cut_off,
                    parameters["prepared_by"], audit, blank.get(title, []),
                )
        outputs[name] = workbook
    audit.transformation("TRA-505", f"{len(outputs)} archivos de subcuentas, entregados juntos en un ZIP")
    return outputs


def cut_off_date(global_files: dict[str, WorkbookFile], audit: AuditLog) -> date:
    """Fecha de corte de los archivos globales, leída de su nombre («… - OCTUBRE-31-26»).

    Los 5 archivos deben tener la misma; si no, se detiene, porque los archivos de las
    subcuentas mezclarían cortes distintos.
    """
    found = {}
    for period, file in global_files.items():
        found[file.file_name] = date_in_name(Path(file.file_name).stem)
    problems = [
        f"«{name}»: no se encontró la fecha de corte en el nombre (por ejemplo «OCTUBRE-31-26»)."
        for name, day in found.items() if day is None
    ]
    days = {day for day in found.values() if day is not None}
    if not problems and len(days) > 1:
        detail = ", ".join(f"«{name}»: {day:%d/%m/%Y}" for name, day in found.items())
        problems.append(f"Los archivos globales tienen fechas de corte distintas ({detail}).")
    if problems:
        for problem in problems:
            audit.note(problem, ok=False)
        raise StageError("No se pudo establecer la fecha de corte.", problems, audit.step_lines())
    day = days.pop()
    audit.note(f"Fecha de corte: {day:%d/%m/%Y}")
    return day


def date_in_name(text: str) -> date | None:
    """Fecha de la forma «OCTUBRE-31-26» (mes en letras, día y año) dentro de un texto."""
    for match in re.finditer(config.CUT_OFF_DATE_PATTERN, text):
        month, day, year = match.groups()
        if month.lower() not in MONTH_NAMES:
            continue
        year = int(year) + 2000 if len(year) == 2 else int(year)
        try:
            return date(year, MONTH_NAMES.index(month.lower()) + 1, int(day))
        except ValueError:
            continue
    return None


def find_sheet(workbook: Workbook, name: str) -> Worksheet | None:
    """Pestaña del libro con ese nombre, sin distinguir mayúsculas ni espacios al inicio o al final
    (en el global 2018 la pestaña es «SUSTITUCION » con un espacio)."""
    wanted = name.strip().casefold()
    return next((sheet for sheet in workbook.worksheets if sheet.title.strip().casefold() == wanted), None)


def period_sheet(
    workbook: Workbook, title: str, source_file: WorkbookFile, period: str, source_name: str,
    file_name: str, cut_off: date, prepared_by: str, audit: AuditLog, blank: list[str] | None = None,
) -> None:
    """Pestaña de periodo: copia de la pestaña de la subcuenta en el archivo global. Reglas
    TRA-501, LIM-501, LIM-503, LIM-504 (celdas de `blank`), LIM-502, TRA-502, TRA-503 y TRA-506. Si la pestaña global no existe, se crea vacía
    (TRA-504) para recordar que hay que conseguir su fuente."""
    source = find_sheet(source_file.workbook, source_name)
    if source is None:
        reason = f"el archivo global {period} no tiene la pestaña «{source_name}»; consiga su fuente"
        workbook.create_sheet(title)
        audit.transformation("TRA-504", EMPTY_SHEET_TEXT.format(title=title, file=file_name, reason=reason))
        audit.note(f"{title}: creada vacía, {reason}", ok=False)
        return

    last_row, last_column = used_area(source)
    table_column = table_last_column(source, last_row, last_column)
    if table_column is None:
        table_column = last_column
        audit.note(f"{title}: no se encontró la fila de totales; se copian todas las columnas", ok=False)
    control = control_cells(source, last_row, table_column)
    if control is not None:
        last_row = control[0]
    sheet = copy_sheet(source, workbook, title, last_row, table_column)
    audit.transformation("TRA-501", f"«{file_name}» › {title}: copia de «{source.title}» del archivo global {period}")

    omitted = loose_cells(source, last_row, table_column, last_column)
    if omitted:
        audit.transformation(
            "LIM-501",
            f"«{file_name}» › {title}: {omitted} celda{'s' if omitted > 1 else ''} a la derecha de la tabla sin copiar",
        )
    if control is not None:
        control_log(control[1], source_file.file_name, file_name, title, audit)
    # Antes de los ajustes, para que una fecha de reporte que se vacía no se actualice primero.
    changed = blank_cells(sheet, blank or [], source, source_file.file_name, audit)
    changed += adjust_cells(sheet, source, source_file.file_name, cut_off, prepared_by, audit)
    shown = show_hidden_columns(sheet)
    if shown:
        audit.transformation("TRA-506", f"«{file_name}» › {title}: {shown} columna{'s' if shown > 1 else ''} oculta{'s' if shown > 1 else ''} en el global, ahora visible{'s' if shown > 1 else ''}")
    extra = f" ({changed} celda{'s' if changed != 1 else ''} ajustada{'s' if changed != 1 else ''})" if changed else ""
    loose = f", {omitted} suma{'s' if omitted != 1 else ''} suelta{'s' if omitted != 1 else ''} sin copiar" if omitted else ""
    hidden = f", {shown} columna{'s' if shown != 1 else ''} oculta{'s' if shown != 1 else ''} visible{'s' if shown != 1 else ''}" if shown else ""
    audit.note(f"{title} ← {period} › «{source.title}»{loose}{hidden}{extra}")


def show_hidden_columns(sheet: Worksheet) -> int:
    """Muestra las columnas ocultas en el global (TRA-506) y devuelve cuántas eran. Una columna
    con ancho 0 tampoco se ve, así que se cuenta como oculta y toma un ancho visible."""
    shown = 0
    for dimension in sheet.column_dimensions.values():
        zero_width = dimension.width is not None and dimension.width < 1
        if dimension.hidden or zero_width:
            dimension.hidden = False
            if zero_width:
                dimension.width = config.SHOWN_COLUMN_WIDTH
            shown += 1
    return shown


def used_area(sheet: Worksheet) -> tuple[int, int]:
    """Última fila y última columna con un valor. El rango que declara la hoja puede ser mucho
    mayor (en los globales de 2018 llega a la columna 16.375 por el formato de celdas vacías)."""
    last_row = last_column = 1
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value is not None and cell.value != "":
                last_row = max(last_row, cell.row)
                last_column = max(last_column, cell.column)
    return last_row, last_column


def table_last_column(sheet: Worksheet, last_row: int, last_column: int) -> int | None:
    """Última columna de la tabla: la última con un encabezado (texto) por encima de la primera
    fila de totales («TOTAL» en las columnas A a C). None si no hay fila de totales."""
    total_row = None
    for row in sheet.iter_rows(min_row=1, max_row=last_row, max_col=config.TOTAL_ROW_COLUMNS):
        if any(isinstance(cell.value, str) and re.match(config.TOTAL_ROW_LABEL, cell.value, re.IGNORECASE) for cell in row):
            total_row = row[0].row
            break
    if total_row is None:
        return None
    columns = [
        cell.column
        for row in sheet.iter_rows(min_row=1, max_row=total_row - 1, max_col=last_column)
        for cell in row
        if isinstance(cell.value, str) and cell.value.strip()
    ]
    return max(columns, default=None)


def loose_cells(sheet: Worksheet, last_row: int, table_column: int, last_column: int) -> int:
    """Celdas con valor a la derecha de la tabla: sumas sueltas que no se copian. Regla LIM-501."""
    if last_column <= table_column:
        return 0
    return sum(
        1
        for row in sheet.iter_rows(min_row=1, max_row=last_row, min_col=table_column + 1, max_col=last_column)
        for cell in row
        if cell.value is not None and cell.value != ""
    )


def control_cells(sheet: Worksheet, last_row: int, table_column: int) -> tuple[int, list] | None:
    """Validación debajo de la última fila «TOTAL RECURSOS…» (LIM-503): devuelve esa fila, hasta
    donde se copia, y las celdas de debajo. None si no hay esa fila o si debajo hay algún texto
    (entonces no es solo la validación y se copia todo)."""
    label_row = None
    for row in sheet.iter_rows(min_row=1, max_row=last_row, max_col=config.TOTAL_ROW_COLUMNS):
        if any(isinstance(cell.value, str) and re.match(config.CONTROL_ROW_LABEL, cell.value, re.IGNORECASE) for cell in row):
            label_row = row[0].row
    if label_row is None or label_row == last_row:
        return None
    cells = [
        cell
        for row in sheet.iter_rows(min_row=label_row + 1, max_row=last_row, max_col=table_column)
        for cell in row
        if cell.value is not None and cell.value != ""
    ]
    if any(not isinstance(cell.value, (int, float)) for cell in cells):
        return None
    return label_row, cells


def control_log(cells: list, source_file: str, file_name: str, title: str, audit: AuditLog) -> None:
    """Registra cada validación sin copiar (LIM-503) y marca con ✗ las que no dan 0, porque
    indican que el detalle de apropiación no cuadra con los recursos asignados."""
    for cell in cells:
        if abs(cell.value) < config.CONTROL_TOLERANCE:
            audit.transformation("LIM-503", f"«{file_name}» › {title}: validación {cell.coordinate} sin copiar, da 0")
            continue
        value = f"{cell.value:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
        audit.transformation("LIM-503", CONTROL_TEXT.format(file=file_name, title=title, cell=cell.coordinate, value=value))
        audit.note(f"{title}: la validación del detalle de apropiación ({cell.coordinate} de «{source_file}») da {value}, debería ser 0", ok=False)


def blank_cells(sheet: Worksheet, cells: list[str], source: Worksheet, source_file: str, audit: AuditLog) -> int:
    """Deja en blanco las celdas de BLANK_CELLS (LIM-504), cada una registrada en el log.
    Devuelve cuántas tenían valor."""
    changed = 0
    for coordinate in cells:
        cell = sheet[coordinate]
        if cell.value is not None:
            audit.change(source_file, cell.row, f"{source.title}!{cell.column_letter}", cell.value, None, "LIM-504")
            cell.value = None
            changed += 1
    return changed


def adjust_cells(
    sheet: Worksheet, source: Worksheet, source_file: str, cut_off: date, prepared_by: str, audit: AuditLog
) -> int:
    """Ajustes de la copia, cada uno registrado en el log: centavos negativos a 0 (LIM-502),
    fecha de reporte (TRA-502) y nombre de quien elabora (TRA-503). Devuelve cuántas celdas cambiaron."""
    changed = 0
    for row in sheet.iter_rows():
        for cell in row:
            value = cell.value
            new = value
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                if config.NEGATIVE_CENTS_LIMIT < value < 0:
                    new, rule = 0, "LIM-502"
            elif isinstance(value, str) and re.search(config.REPORT_DATE_LABEL, value, re.IGNORECASE):
                new, rule = report_date_text(value, cut_off), "TRA-502"
            elif isinstance(value, str) and re.match(config.PREPARED_BY_LABEL, value.strip()):
                label = re.match(config.PREPARED_BY_LABEL, value.strip()).group(1)
                new, rule = f"{label}{prepared_by}", "TRA-503"
            if new != value:
                cell.value = new
                audit.change(source_file, cell.row, f"{source.title}!{cell.column_letter}", value, new, rule)
                changed += 1
    return changed


def report_date_text(text: str, cut_off: date) -> str:
    """El rótulo de la fecha de reporte con la fecha de corte, conservando su separador
    («FECHA DE REPORTE : 30/09/2026» → «FECHA DE REPORTE : 31/10/2026»)."""
    def replace(match: re.Match) -> str:
        separator = match.group(1)
        return cut_off.strftime(f"%d{separator}%m{separator}%Y")
    return re.sub(config.REPORT_DATE_VALUE, replace, text)


def detail_records(base: pd.DataFrame, audit: AuditLog) -> dict[str, pd.DataFrame]:
    """Registros de la pestaña BASE agrupados por SUBCUENTA (sin distinguir mayúsculas, tildes ni
    espacios), en el orden de BASE. Informa las subcuentas de BASE que no tienen archivo."""
    keys = base["SUBCUENTA"].map(lambda value: comparable_text(value) if isinstance(value, str) else "")
    groups = {key: base[keys == key] for key in dict.fromkeys(keys) if key}
    active = {comparable_text(s["base_subaccount"]) for s in config.SUBACCOUNTS.values() if s.get("base_subaccount")}
    audit.note(f"{len(base)} registros de {len(groups)} subcuentas")
    unused = [
        f"{frame['SUBCUENTA'].iloc[0]} ({len(frame)})" for key, frame in groups.items() if key not in active
    ]
    if unused:
        audit.note(f"Sin archivo de subcuenta (no están activas), no se usan: {', '.join(unused)}")
    blank = int((keys == "").sum())
    if blank:
        audit.note(f"{blank} fila{'s' if blank > 1 else ''} sin SUBCUENTA (por ejemplo, sumas sueltas al final), no se usa{'n' if blank > 1 else ''}")
    return groups


def detail_sheet(
    workbook: Workbook, title: str, structure: str, base_name: str, records: pd.DataFrame | None,
    file_name: str, audit: AuditLog,
) -> None:
    """Detalle de compromisos: los registros de la subcuenta en BASE, con las columnas del detalle
    (TRA-507), y la fila TOTAL al final (TRA-508). Sin registros, quedan solo los encabezados."""
    rows = config.EMPTY_SHEETS[structure]
    headers = [" ".join(str(h).split()) if h is not None else "" for h in rows[-1]]
    sheet = workbook.create_sheet(title)
    layout = config.DETAIL_LAYOUT
    header_style = detail_header_style(layout)
    for column, (text, header) in enumerate(zip(rows[-1], headers), start=1):
        cell = sheet.cell(1, column, text)
        style_cell(cell, header_style, fill=layout["header_fills"].get(header))
        width = layout["widths"].get(header, layout["default_width"])
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.row_dimensions[1].height = layout["header_height"]
    sheet.freeze_panes = "A2"
    if records is None or records.empty:
        audit.transformation("TRA-504", EMPTY_SHEET_TEXT.format(
            title=title, file=file_name, reason=f"la pestaña BASE no tiene registros de «{base_name}»"))
        audit.note(f"{title}: creada vacía, la pestaña BASE no tiene registros de «{base_name}»", ok=False)
        return
    sources = [config.DETAIL_SOURCE_COLUMNS.get(header) for header in headers]
    first, last = 2, len(records) + 1
    for number, record in enumerate(records.itertuples(index=False), start=first):
        values = dict(zip(records.columns, record))
        for column, source in enumerate(sources, start=1):
            value = cell_value(values.get(source)) if source else None
            if value is not None:
                sheet.cell(number, column, value)
    data_style(sheet, headers, first, last, layout)

    totals = [None] * len(headers)
    totals[0] = config.DETAIL_TOTAL_LABEL
    for position, header in enumerate(headers):
        if header in config.DETAIL_TOTAL_COLUMNS:
            totals[position] = sum(
                value for value in (sheet.cell(row, position + 1).value for row in range(first, last + 1))
                if isinstance(value, (int, float))
            )
    for position, header in enumerate(headers):
        cell = sheet.cell(last + 1, position + 1, totals[position])
        style_cell(cell, header_style, number_format=layout["formats"].get(header) if totals[position] is not None else None)
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last}"
    count = len(records)
    audit.transformation("TRA-507", f"«{file_name}» › {title}: {count} registros de «{base_name}» de la pestaña BASE")
    audit.transformation("TRA-508", f"«{file_name}» › {title}: fila TOTAL")
    audit.note(f"{title} ← BASE › «{base_name}»: {count} registros y fila TOTAL")


def cell_value(value):
    """Valor de BASE tal como se escribe en el detalle: las celdas vacías quedan vacías."""
    if value is None or (isinstance(value, float) and pd.isna(value)) or value == "":
        return None
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    return value


def detail_header_style(layout: dict) -> dict:
    """Fuente, relleno, bordes y alineación de los encabezados (y de la fila TOTAL) del detalle."""
    header = layout["header"]
    return {
        "font": Font(name=header["font"], size=header["size"], bold=header["bold"], color=header["color"]),
        "fill": header["fill"],
        "alignment": Alignment(horizontal="center", vertical="center", wrap_text=True),
    }


def style_cell(cell, style: dict, fill: str | None = None, number_format: str | None = None) -> None:
    """Aplica a una celda el estilo de `detail_header_style` (o uno de datos), con bordes finos."""
    cell.font = style["font"]
    color = fill or style.get("fill")
    if color:
        cell.fill = PatternFill("solid", start_color=color, end_color=color)
    cell.border = THIN_BORDER
    cell.alignment = style["alignment"]
    if number_format:
        cell.number_format = number_format


def data_style(sheet: Worksheet, headers: list[str], first: int, last: int, layout: dict) -> None:
    """Formato de las filas de datos del detalle, columna por columna.

    Registrar un formato en el libro es lento, así que se aplica a la primera celda de cada
    columna y las demás reciben la misma referencia (`_style`): con 7.000 filas pasa de
    minutos a segundos.
    """
    data = layout["data"]
    font = Font(name=data["font"], size=data["size"])
    for column, header in enumerate(headers, start=1):
        horizontal = "left" if header in layout["left_columns"] else "center"
        style = {"font": font, "alignment": Alignment(horizontal=horizontal, vertical="center", wrap_text=True)}
        model = sheet.cell(first, column)
        style_cell(model, style, number_format=layout["formats"].get(header))
        for row in range(first + 1, last + 1):
            sheet.cell(row, column)._style = copy(model._style)


def empty_sheet(workbook: Workbook, title: str, structure: str, file_name: str, audit: AuditLog) -> None:
    """Pestaña sin fuente: solo sus encabezados, para completarla a mano. Regla TRA-504."""
    header_sheet(workbook, title, config.EMPTY_SHEETS[structure], config.EMPTY_SHEET_HEADER)
    reason = "todavía no tiene fuente; complétela a mano"
    audit.transformation("TRA-504", EMPTY_SHEET_TEXT.format(title=title, file=file_name, reason=reason))
    audit.note(f"{title}: creada vacía, solo con encabezados (sin fuente)", ok=False)


def result_notice(audit: AuditLog) -> list[str]:
    """Aviso al terminar: cuántos archivos se generaron y qué pestañas hay que completar a mano."""
    files = next((t.detail for t in audit.transformations if t.rule == "TRA-505"), "")
    empty: dict[str, list[str]] = {}
    for item in audit.transformations:
        match = EMPTY_SHEET_PATTERN.match(item.detail) if item.rule == "TRA-504" else None
        if match:
            empty.setdefault(match.group(1), []).append(match.group(2))
    lines = [f"Se generaron {files}."] if files else []
    if empty:
        lines.append("Pestañas creadas vacías, para completar a mano o conseguir su fuente:")
        for title, names in empty.items():
            where = names[0] if len(names) == 1 else f"{len(names)} archivos"
            lines.append(f"  {title}: {where}")
    controls = [CONTROL_PATTERN.match(t.detail) for t in audit.transformations if t.rule == "LIM-503"]
    controls = [match for match in controls if match]
    if controls:
        lines.append("Validaciones del detalle de apropiación distintas de 0 (revise el detalle en el global):")
        lines.extend(f"  {match.group(1)} › {match.group(2)}: {match.group(3)}" for match in controls)
    return lines
