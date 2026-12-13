"""Pruebas de la Etapa 5 - Ejecución de los PPO."""

import zipfile
from datetime import date, datetime
from io import BytesIO

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from core.runner import StageError, expected_file_matches, run_stage
from core.stage import input_specs
from stages import STAGES, stage_04_payment_detail, stage_05_ppo_execution
from stages.stage_05_ppo_execution import config
from stages.stage_05_ppo_execution.process import date_in_name

# Nombres reales de los 5 archivos de la ejecución global.
GLOBAL_NAMES = {
    "2018": "Ejecución POA 2018 - OCTUBRE-31-26.xlsx",
    "2019": "Ejecución POA 2019 - OCTUBRE-31-26.xlsx",
    "2020": "Ejecución POA 2020 - OCTUBRE-31-26.xlsx",
    "2021": "Ejecución PPO 2021 - OCTUBRE-31-26.xlsx",
    "2022-2030": "Ejecución PPO 2022 - 2030 - OCTUBRE-31-26.xlsx",
}
PARAMETERS = {"prepared_by": "Persona de prueba"}

# Pestaña de una subcuenta en un archivo global: título combinado, fecha de reporte, encabezados
# en la fila 2, una fila de datos con centavos negativos, la fila TOTAL con una suma suelta a la
# derecha de la tabla (E4) y la firma.
SUBACCOUNT_ROWS = [
    ["EJECUCIÓN", None, None, "FECHA DE REPORTE : 30/09/2026"],
    ["CONCEPTO", "ASIGNADO", "COMPROMETIDO", "DISPONIBLE"],
    ["Proyecto", 100, -0.16, 100.16],
    ["TOTAL", 100, -0.16, 100.16, 999],
    [],
    ["Elaboró:  Otra persona"],
    [],
    ["DETALLE DE APROPIACIÓN DE RECURSOS"],
    ["TOTAL RECURSOS APROPIACIÓN", None, 100],
    [None, None, 0.37],  # Validación: total del detalle menos recursos asignados (LIM-503)
]


def global_file(period: str, sheets: list[str], name: str | None = None) -> BytesIO:
    """Archivo global del periodo con una pestaña igual (SUBACCOUNT_ROWS) por cada nombre."""
    workbook = Workbook()
    workbook.remove(workbook.active)
    for title in sheets:
        sheet = workbook.create_sheet(title)
        for row in SUBACCOUNT_ROWS:
            sheet.append(row)
        sheet.merge_cells("A1:C1")
        sheet["A2"].font = Font(bold=True)
        sheet.column_dimensions["A"].width = 30
        sheet.column_dimensions["B"].hidden = True
        sheet.column_dimensions["C"].width = 0.5  # Casi 0: openpyxl no guarda el ancho 0
    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    buffer.name = name or GLOBAL_NAMES[period]
    return buffer


def global_files(names: dict[str, str] = GLOBAL_NAMES) -> list[BytesIO]:
    """Los 5 globales con las pestañas de PDET (en 2022-2030, «PDET» y «PDET (2)»)."""
    sheets = {"2022-2030": ["PDET", "PDET (2)"]}
    return [global_file(period, sheets.get(period, ["PDET"]), name) for period, name in names.items()]


PDET_BASE = "PROGRAMAS DE DESARROLLO CON ENFOQUE TERRITORIAL -PDET"


def b2_file(rows: list[dict] | None = None, drop: str | None = None) -> BytesIO:
    """Archivo B2 con la pestaña BASE: las columnas declaradas, una columna que no se usa, una
    columna sin encabezado con datos (cálculos auxiliares) y los registros de `rows`."""
    if rows is None:
        rows = [
            {"ITEM": 2, "TERCERO": "Tercero dos", "SUBCUENTA": PDET_BASE, "POA-PPO (2)": "PPO 2022",
             "Fecha CDP (FCP 2019)": datetime(2026, 3, 4), "TOTAL COMPROMETIDO": 100.5,
             "TOTAL PAGADO": 40, "PENDIENTE POR PAGAR": 60.5},
            {"ITEM": 1, "TERCERO": "Tercero uno", "SUBCUENTA": "JUSTICIA ESPECIAL PARA LA PAZ",
             "TOTAL COMPROMETIDO": 7},
            {"ITEM": 3, "TERCERO": "Tercero tres", "SUBCUENTA": " programas de desarrollo con enfoque territorial -pdet",
             "TOTAL COMPROMETIDO": 10, "TOTAL PAGADO": 10, "PENDIENTE POR PAGAR": 0},
        ]
    columns = [c for c in config.INPUTS["b2_budget"]["columns"] if c != drop] + ["POA-PPO", None]
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "BASE"
    sheet.append(columns)
    for row in rows:
        sheet.append([row.get(c) if c else "auxiliar" for c in columns])
    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    buffer.name = "B2_PPT0_REVISADA Oct-31-26.xlsx"
    return buffer


def run(files: list | None = None, parameters: dict | None = PARAMETERS, b2: BytesIO | None = None):
    inputs = {"ppo_global": files or global_files(), "b2_budget": [b2 or b2_file()]}
    return run_stage(stage_05_ppo_execution, inputs, parameters=parameters)


def output_files(result) -> dict[str, Workbook]:
    """Libros del ZIP de salida, por nombre de archivo."""
    with zipfile.ZipFile(BytesIO(result.output_bytes)) as archive:
        return {name: load_workbook(BytesIO(archive.read(name))) for name in archive.namelist()}


def matches(names: list[str]) -> list[tuple[str, str, bool]]:
    spec = input_specs(stage_05_ppo_execution)[0]
    files = [global_file("2018", ["PDET"], name) for name in names]
    return [(m.expected, m.file_name, m.ok) for m in expected_file_matches(spec, files)]


def test_stage_is_registered_after_stage_4():
    assert STAGES[3:5] == [stage_04_payment_detail, stage_05_ppo_execution]


def test_inputs_are_the_global_files_and_the_b2():
    # Los archivos de las subcuentas del mes anterior no se cargan: todo lo que aportaban
    # (pestañas, nombres, encabezados) se declara en la configuración.
    specs = input_specs(stage_05_ppo_execution)
    assert [s.key for s in specs] == ["ppo_global", "b2_budget"]
    spec = specs[0]
    assert spec.multiple and spec.required and spec.workbook
    assert list(spec.expected_files) == ["2018", "2019", "2020", "2021", "2022-2030"]
    b2 = specs[1]
    assert b2.required and b2.sheet == "BASE" and b2.fast_read and b2.ignore_unnamed_columns


def test_each_global_file_is_recognized_by_its_name():
    names = list(GLOBAL_NAMES.values())
    assert matches(names) == [(period, name, True) for period, name in GLOBAL_NAMES.items()]


def test_cut_off_date_in_the_name_does_not_change_the_period():
    # La fecha de corte con el año completo (2020) no debe confundirse con el periodo.
    name = "Ejecución POA 2018 - NOVIEMBRE-30-2020.xlsx"
    assert ("2018", name, True) in matches([name])


def test_missing_repeated_and_unknown_files_are_marked():
    first = GLOBAL_NAMES["2018"]
    names = [first, first.replace("31-26", "31-26 (1)"), "Ejecucion 2019.xlsx"]
    rows = matches(names)
    assert ("2018", names[0], False) in rows and ("2018", names[1], False) in rows
    assert ("2019", "", False) in rows
    assert ("", "Ejecucion 2019.xlsx", False) in rows


def test_stops_if_a_period_is_missing():
    with pytest.raises(StageError) as error:
        run(global_files()[:4])
    assert any("falta el archivo de periodo 2022-2030" in p for p in error.value.problems)


def test_cut_off_date_is_read_from_the_names():
    assert date_in_name("Ejecución POA 2018 - OCTUBRE-31-26") == date(2026, 10, 31)
    assert date_in_name("Ejecución PPO 2022 - 2030 - noviembre-30-2026") == date(2026, 11, 30)
    assert date_in_name("Ejecución POA 2018") is None


def test_stops_if_the_global_files_have_different_cut_off_dates():
    names = {**GLOBAL_NAMES, "2021": "Ejecución PPO 2021 - SEPTIEMBRE-30-26.xlsx"}
    with pytest.raises(StageError) as error:
        run(global_files(names))
    assert any("fechas de corte distintas" in p for p in error.value.problems)


def test_prepared_by_is_required():
    with pytest.raises(StageError) as error:
        run(parameters={})
    assert any("Elaboró" in p for p in error.value.problems)


def test_generates_one_file_per_subaccount_in_a_zip():
    result = run()
    assert result.output_file_name == "ppo_execution_E05_procesado.zip"
    files = output_files(result)
    assert len(files) == len(config.SUBACCOUNTS)
    assert "POA-PPO PDET 31-10-26.xlsx" in files and "PPO ADR 31-10-26.xlsx" in files
    pdet = files["POA-PPO PDET 31-10-26.xlsx"]
    assert pdet.sheetnames == [title for title, _, _ in config.SUBACCOUNTS["PDET"]["sheets"]]


def test_period_sheet_is_a_copy_of_the_global_sheet_with_adjustments():
    sheet = output_files(run())["POA-PPO PDET 31-10-26.xlsx"]["POA 2019"]
    assert sheet["A3"].value == "Proyecto" and sheet["B3"].value == 100
    assert sheet["A1"].value == "EJECUCIÓN" and "A1:C1" in [str(r) for r in sheet.merged_cells.ranges]
    assert sheet["A2"].font.b and sheet.column_dimensions["A"].width == 30
    # Fecha de reporte = fecha de corte, conservando el rótulo (TRA-502).
    assert sheet["D1"].value == "FECHA DE REPORTE : 31/10/2026"
    # Centavos negativos a 0 (LIM-502); los demás valores no cambian.
    assert sheet["C3"].value == 0 and sheet["D3"].value == 100.16
    # La suma suelta a la derecha de la tabla no se copia (LIM-501).
    assert sheet.max_column == 4  # Antes de leer E4: leerla crea la celda
    # Nombre de quien elabora (TRA-503).
    assert sheet["A6"].value == "Elaboró:  Persona de prueba"


def test_configured_cells_are_left_blank(monkeypatch):
    """La segunda fecha de reporte de TEJIENDO PAZ (R3 de POA 2020) queda en blanco (LIM-504);
    aquí se prueba con D1 de POA 2019 de PDET, la fecha de reporte del global de prueba."""
    monkeypatch.setattr(config, "BLANK_CELLS", {"PDET": {"POA 2019": ["D1"]}})
    result = run()
    files = output_files(result)
    assert files["POA-PPO PDET 31-10-26.xlsx"]["POA 2019"]["D1"].value is None
    # Las demás pestañas se ajustan como siempre (TRA-502).
    assert files["POA-PPO PDET 31-10-26.xlsx"]["POA 2020"]["D1"].value == "FECHA DE REPORTE : 31/10/2026"
    blanked = [c for c in result.audit.changes if c.rule == "LIM-504"]
    assert len(blanked) == 1 and blanked[0].old_value == "FECHA DE REPORTE : 30/09/2026"
    assert blanked[0].column == "PDET!D"


def test_adjustments_are_in_the_log():
    result = run()
    rules = {change.rule for change in result.audit.changes}
    assert {"LIM-502", "TRA-502", "TRA-503"} <= rules
    assert any(t.rule == "LIM-501" for t in result.audit.transformations)


def test_sheet_missing_in_the_global_file_is_created_empty_and_reported():
    result = run()
    # Los globales de prueba solo tienen PDET: la pestaña de ADR no existe en 2022-2030.
    sheet = output_files(result)["PPO ADR 31-10-26.xlsx"]["PPO 2024 - 2027"]
    assert sheet.max_row == 1 and sheet["A1"].value is None
    assert any("PPO 2024 - 2027" in line for line in result.notice)
    assert any("PPO 2024 - 2027: creada vacía" in line for line in result.audit.step_lines())


def test_sheets_without_source_are_created_with_their_headers():
    result = run()
    pdet = output_files(result)["POA-PPO PDET 31-10-26.xlsx"]
    payments = pdet["Detalle Pagos"]
    assert [c.value for c in payments[1]] == config.EMPTY_SHEETS["PAYMENTS_PDET"][0] and payments.max_row == 1
    assert any(line.startswith("  Detalle Pagos") for line in result.notice)


def test_detail_comes_from_the_b2_base_sheet():
    result = run()
    detail = output_files(result)["POA-PPO PDET 31-10-26.xlsx"]["Detalle POA - PPO"]
    headers = [" ".join(str(c.value).split()) for c in detail[1]]
    column = {header: position + 1 for position, header in enumerate(headers)}
    # Solo los registros de PDET (sin distinguir mayúsculas ni espacios), en el orden de BASE,
    # justo debajo de los encabezados, y la fila TOTAL con las sumas.
    assert [detail.cell(row, 1).value for row in range(2, 5)] == [2, 3, "TOTAL"]
    assert detail.cell(2, column["TERCERO"]).value == "Tercero dos"
    assert detail.cell(2, column["POA-PPO"]).value == "PPO 2022"  # Sale de «POA-PPO (2)»
    date_cell = detail.cell(2, column["Fecha CDP (FCP 2019)"])
    assert date_cell.value == datetime(2026, 3, 4) and date_cell.number_format == "dd/mm/yyyy"
    total = column["TOTAL COMPROMETIDO - TOTAL CON CDP"]
    assert detail.cell(4, total).value == 110.5 and detail.cell(4, total).font.b
    assert detail.cell(4, column["TOTAL PAGADO"]).value == 50
    assert detail.cell(4, column["PENDIENTE POR PAGAR"]).value == 60.5
    assert detail.max_row == 4
    assert any(t.rule == "TRA-507" and "2 registros" in t.detail for t in result.audit.transformations)
    assert any(t.rule == "TRA-508" for t in result.audit.transformations)
    assert any("JUSTICIA ESPECIAL PARA LA PAZ (1)" in line for line in result.audit.step_lines())


def test_detail_without_records_is_created_empty_and_reported():
    result = run()
    detail = output_files(result)["PPO ADR 31-10-26.xlsx"]["Detalle PPO"]
    assert detail.max_row == 1
    assert any("Detalle PPO: creada vacía, la pestaña BASE no tiene registros" in line for line in result.audit.step_lines())
    assert any(line.startswith("  Detalle PPO") for line in result.notice)


def test_stops_if_the_b2_lacks_a_column():
    with pytest.raises(StageError) as error:
        run(b2=b2_file(drop="TOTAL PAGADO"))
    assert any("EST-003" in p and "TOTAL PAGADO" in p for p in error.value.problems)


def test_configuration_is_consistent():
    periods = set(config.INPUTS["ppo_global"]["expected_files"])
    for subaccount, settings in config.SUBACCOUNTS.items():
        assert settings["prefix"] in ("POA-PPO", "PPO"), subaccount
        titles = [title for title, _, _ in settings["sheets"]]
        assert len(titles) == len(set(titles)), subaccount
        for title, period, source in settings["sheets"]:
            assert len(title) <= 31 and title == title.strip(), (subaccount, title)
            if period is None:
                assert source in config.EMPTY_SHEETS, (subaccount, title)
                if source in config.DETAIL_SHEETS:
                    headers = [" ".join(h.split()) for h in config.EMPTY_SHEETS[source][0]]
                    assert all(h in config.DETAIL_SOURCE_COLUMNS for h in headers), (subaccount, title)
            else:
                assert period in periods, (subaccount, title)
    # Cada celda en blanco (LIM-504) es de una pestaña de periodo de una subcuenta que existe.
    for subaccount, sheets in config.BLANK_CELLS.items():
        periods_by_title = {title: period for title, period, _ in config.SUBACCOUNTS[subaccount]["sheets"]}
        for title in sheets:
            assert periods_by_title.get(title) is not None, (subaccount, title)


def test_hidden_columns_of_the_global_sheet_are_shown():
    result = run()
    sheet = output_files(result)["POA-PPO PDET 31-10-26.xlsx"]["POA 2019"]
    assert not sheet.column_dimensions["B"].hidden
    assert sheet.column_dimensions["C"].width == config.SHOWN_COLUMN_WIDTH
    assert any(t.rule == "TRA-506" and "POA 2019: 2 columnas" in t.detail for t in result.audit.transformations)


def test_control_below_the_appropriation_total_is_not_copied():
    result = run()
    sheet = output_files(result)["POA-PPO PDET 31-10-26.xlsx"]["POA 2019"]
    assert sheet.max_row == 9 and sheet["A9"].value == "TOTAL RECURSOS APROPIACIÓN"
    assert any(t.rule == "LIM-503" and "POA 2019: validación C10 sin copiar, da 0" in t.detail for t in result.audit.transformations)
    assert not any(line.startswith("Validaciones") for line in result.notice)


def test_control_different_from_0_is_reported():
    files = global_files()
    files[1] = global_file("2019", ["PDET"])
    workbook = load_workbook(files[1])
    workbook["PDET"]["C10"] = -1500.5
    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    buffer.name = GLOBAL_NAMES["2019"]
    files[1] = buffer
    result = run(files)
    assert output_files(result)["POA-PPO PDET 31-10-26.xlsx"]["POA 2019"].max_row == 9
    assert "  POA-PPO PDET 31-10-26.xlsx › POA 2019: -1.500,50" in result.notice
    assert any("✗" in line and "POA 2019: la validación" in line for line in result.audit.step_lines())


def test_detail_has_the_format_of_the_subaccount_files():
    detail = output_files(run())["POA-PPO PDET 31-10-26.xlsx"]["Detalle POA - PPO"]
    headers = [" ".join(str(c.value).split()) for c in detail[1]]
    column = {header: position + 1 for position, header in enumerate(headers)}
    layout = config.DETAIL_LAYOUT
    item = detail.cell(1, 1)
    assert item.fill.fgColor.rgb.endswith(layout["header"]["fill"]) and item.font.b
    assert item.font.color.rgb.endswith("FFFFFF") and item.alignment.wrap_text
    assert detail.cell(1, column["CDP (FCP 2018)"]).fill.fgColor.rgb.endswith("FF0000")
    assert detail.cell(1, column["CDP (FCP 2019)"]).fill.fgColor.rgb.endswith("92D050")
    assert detail.row_dimensions[1].height == layout["header_height"]
    assert detail.column_dimensions["C"].width == layout["widths"]["TERCERO"]
    tercero = detail.cell(3, column["TERCERO"])
    assert tercero.alignment.horizontal == "left" and tercero.border.left.style == "thin"
    assert tercero.font.name == "Calibri Light" and tercero.font.sz == 10
    amount = detail.cell(3, column["TOTAL PAGADO"])
    assert amount.number_format == config.DETAIL_CURRENCY_FORMAT
    total = detail.cell(4, column["TOTAL PAGADO"])
    assert total.fill.fgColor.rgb.endswith(layout["header"]["fill"]) and total.number_format == config.DETAIL_CURRENCY_FORMAT
    assert detail.freeze_panes == "A2" and detail.auto_filter.ref == f"A1:{detail.cell(1, len(headers)).column_letter}3"
