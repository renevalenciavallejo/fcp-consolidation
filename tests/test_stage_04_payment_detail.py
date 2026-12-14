"""Etapa 4: carga del archivo procesado en la Etapa 3 y archivo con el formato del Detalle de pago."""

from datetime import date, datetime
from io import BytesIO

import pandas as pd

import pytest
from openpyxl import load_workbook

from core.audit import AuditLog
from core.runner import StageError, file_name_warnings, run_stage, validate_input
from core.stage import applied_rules, input_specs, stage_rules
from core.writer import ExcelFormula
from stages import STAGES, stage_03_ap_voucher_validation, stage_04_payment_detail
from stages.stage_04_payment_detail.config import (
    ACCOUNTING_FORMAT,
    COLUMN_MAPPING,
    DATE_FORMAT,
    FIXED_VALUES,
    FUNDING_SOURCES,
    SUBTRUST_NAMES,
    SUBTRUST_RELATIONS,
    SUBTRUST_RESOURCES,
    OUTPUT_LAYOUT,
)
from stages.stage_04_payment_detail.process import (
    add_budget_sources,
    add_penalties,
    add_prefix,
    as_number,
    assign_contract_by_concept,
    assign_forced_contract,
    assign_from_subtrust,
    assign_generation_year,
    assign_billing_period,
    assign_payment_type,
    assign_validity,
    billing_period,
    contract_by_concept,
    contract_number,
)
from tests.helpers import make_xlsx
from tests.test_stage_01_ety_cleaning import OUTPUT_COLUMNS, ety_file
from tests.test_stage_03_ap_voucher_validation import run as run_stage_3
from tests.test_stage_03_ap_voucher_validation import stage_2_output

# Las 34 columnas del Detalle de pago, en orden (DetallePagoEjemploFormato.xlsx).
DETAIL_COLUMNS = [
    "ITEM", "IDENTIFICACION", "TERCERO", "FECHA_DE_PAGO", "VR_BRUTO", "VR_RTEFTE", "VR_RETEIVA",
    "VR_RETEICA", "VR_TASAS", "VR_NETO", "VALIDACION", "ASIENTO", "COMPROBANTE", "NO_SEC_DOC",
    "CONTRATO", "VIGENCIA", "SUBFIDEICOMISO", "NOMBRE_SUBFIDEICOMISO_PAGO", "CUENTA", "TIPO_DE_PAGO",
    "NO_BENEFICIARIOS", "CONCEPTO", "FIDUCIARIA_QUE_EFECTUO_EL_PAGO", "INFORME_SEMANAL",
    "PERIODO_DE_COBRO", "RECURSOS", "PROGRAMA", "GL", "Q_PAGOS", "CONTRATO_2",
    "AMORTIZACION_ANTICIPO", "MULTA", "FUENTE_DE_RECURSOS", "RANGO",
]


def stage_3_output():
    """Archivo procesado en la Etapa 3, tal como lo descarga el usuario."""
    result = run_stage_3(stage_2_output())
    file = BytesIO(result.output_bytes)
    file.name = result.output_file_name
    return file


# Número de la semana que se escribe al procesar (obligatorio, sin valor por defecto).
WEEK = {"weekly_report": "1010"}


def run(*files):
    return run_stage(stage_04_payment_detail, {"ety_processed": list(files)}, parameters=WEEK)


def output_sheet(result):
    return load_workbook(BytesIO(result.output_bytes)).active


def test_stage_4_is_registered_after_stage_3():
    assert STAGES[2:4] == [stage_03_ap_voucher_validation, stage_04_payment_detail]


def test_expected_columns_are_the_stage_3_output():
    assert list(stage_04_payment_detail.INPUTS["ety_processed"]["columns"]) == OUTPUT_COLUMNS


def test_stage_3_output_is_accepted():
    result = run(stage_3_output())
    assert result.output_file_name == "ETY_sept_E04_procesado.xlsx"
    assert result.log_file_name == "ETY_sept_E04_log.xlsx"
    assert result.summary.rows_read == 2


def test_original_report_is_rejected():
    with pytest.raises(StageError) as error:
        run(ety_file())
    assert any("EST-003" in p for p in error.value.problems)


def test_columns_out_of_order_are_rejected():
    columns = list(OUTPUT_COLUMNS)
    columns[0], columns[1] = columns[1], columns[0]
    with pytest.raises(StageError) as error:
        run(make_xlsx([columns, [None] * len(columns)], sheet="sheet1"))
    assert any("EST-008" in p for p in error.value.problems)


def test_only_one_file_allowed():
    with pytest.raises(StageError) as error:
        run(stage_3_output(), stage_3_output())
    assert any("EST-007" in p and "un solo archivo" in p for p in error.value.problems)


def test_name_without_stage_3_mark_warns():
    spec = input_specs(stage_04_payment_detail)[0]
    assert file_name_warnings(spec, [make_xlsx([["x"]], name="ETY_sept_E02_procesado.xlsx")])
    assert not file_name_warnings(spec, [make_xlsx([["x"]], name="ETY_sept_E03_procesado.xlsx")])


def test_ety_is_validated_on_upload():
    data = validate_input(stage_04_payment_detail, "ety_processed", [stage_3_output()])
    assert len(data) == 2
    with pytest.raises(StageError):
        validate_input(stage_04_payment_detail, "ety_processed", [ety_file()])


def test_applied_rules():
    codes = [code for code, _ in applied_rules(stage_04_payment_detail)]
    assert codes == [
        "EST-007", "EST-001", "EST-003", "EST-004", "EST-005", "EST-006", "EST-008", "TRA-401", "TRA-402", "TRA-405", "TRA-411",
        "TRA-415", "TRA-412", "TRA-414",
        "TRA-407", "TRA-408", "TRA-406", "TRA-403", "TRA-404", "TRA-416", "TRA-413", "TRA-409", "TRA-410", "VAL-401", "VAL-402",
    ]


def test_output_has_the_payment_detail_columns():
    result = run(stage_3_output())
    sheet = output_sheet(result)
    assert sheet.title == "Hoja1"
    assert [c.value for c in sheet[1]] == DETAIL_COLUMNS
    assert [a.rule for a in result.audit.transformations] == [
        "TRA-401", "TRA-402", "TRA-402", "TRA-402", "TRA-402", "TRA-402", "TRA-405", "TRA-411", "TRA-415",
        "TRA-412", "TRA-414", "TRA-407", "TRA-408", "TRA-406", "TRA-403", "TRA-404", "TRA-409", "TRA-410",
    ]


def test_ety_values_are_copied_row_by_row_without_changes():
    ety = validate_input(stage_04_payment_detail, "ety_processed", [stage_3_output()])
    result = run(stage_3_output())
    sheet = output_sheet(result)
    assert result.summary.rows_output == len(ety) == 2
    assert sheet.max_row == 3
    for position, (_, record) in enumerate(ety.iterrows()):
        row = position + 2
        for ety_column, detail_column in COLUMN_MAPPING.items():
            cell = sheet.cell(row, DETAIL_COLUMNS.index(detail_column) + 1)
            expected = record[ety_column]
            if detail_column in ("IDENTIFICACION", "SUBFIDEICOMISO", "CUENTA"):
                expected = int(expected)   # Se escribe como número (ver test_identification_is_written_as_number)
            if detail_column == "COMPROBANTE":
                expected = f"656-{expected}"   # Con el prefijo (ver test_voucher_gets_the_656_prefix)
            assert cell.value == expected, (row, detail_column)
    # Las columnas sin correspondencia quedan vacías.
    filled = [
        *COLUMN_MAPPING.values(), *FIXED_VALUES, "VALIDACION", "CONTRATO", "VIGENCIA", "CONTRATO_2", "RANGO", "INFORME_SEMANAL",
        "TIPO_DE_PAGO", "NO_BENEFICIARIOS",
        *[relation["column"] for relation in SUBTRUST_RELATIONS],
    ]
    unmapped = [c for c in DETAIL_COLUMNS if c not in filled]
    assert all(sheet.cell(2, DETAIL_COLUMNS.index(c) + 1).value is None for c in unmapped)
    assert "2 registros del reporte ETY copiados" in "\n".join(result.audit.step_lines())


def test_identification_is_written_as_number():
    result = run(stage_3_output())
    sheet = output_sheet(result)
    assert sheet["B2"].value == 12345678 and sheet["B2"].data_type == "n"
    assert "IDENTIFICACION: 2 valores escritos como número" in "\n".join(result.audit.step_lines())


@pytest.mark.parametrize(
    ("value", "expected"),
    [("1085283965", 1085283965), ("0012345", "0012345"), ("900123456-1", "900123456-1"), (None, None), (77178085, 77178085)],
)
def test_only_plain_digits_become_numbers(value, expected):
    assert as_number(value) == expected


def test_new_columns_are_mapped():
    assert COLUMN_MAPPING["Asiento"] == "ASIENTO"
    assert COLUMN_MAPPING["Comprobante"] == "COMPROBANTE"
    assert COLUMN_MAPPING["Nº Sec Doc"] == "NO_SEC_DOC"
    assert COLUMN_MAPPING["Más Info"] == "CONCEPTO"
    assert COLUMN_MAPPING["Subfideicomiso"] == "SUBFIDEICOMISO"
    assert COLUMN_MAPPING["Cuenta"] == "CUENTA"
    assert COLUMN_MAPPING["Programa"] == "PROGRAMA"


def test_voucher_gets_the_656_prefix():
    result = run(stage_3_output())
    sheet = output_sheet(result)
    assert [sheet["M2"].value, sheet["M3"].value] == ["656-00000101", "656-00000102"]
    assert "COMPROBANTE: prefijo «656-» agregado a 2 valores" in "\n".join(result.audit.step_lines())


@pytest.mark.parametrize(("value", "expected"), [("00153414", "656-00153414"), ("656-00153414", "656-00153414"), (None, None)])
def test_prefix_is_added_once_and_empty_stays_empty(value, expected):
    detail = pd.DataFrame({"COMPROBANTE": [value]}, dtype=object)
    add_prefix(detail, "COMPROBANTE", "656-", AuditLog(stage_rules(stage_04_payment_detail)))
    assert detail["COMPROBANTE"][0] == expected


def test_validation_is_the_difference_formula_of_each_row():
    sheet = output_sheet(run(stage_3_output()))
    assert sheet["K2"].value == "=E2-F2-G2-H2-I2-J2"
    assert sheet["K3"].value == "=E3-F3-G3-H3-I3-J3"
    assert sheet["K2"].number_format == ACCOUNTING_FORMAT


def test_subtrust_is_written_as_number():
    result = run(stage_3_output())
    sheet = output_sheet(result)
    assert sheet["Q2"].value == 1002 and sheet["Q2"].data_type == "n"
    assert "SUBFIDEICOMISO: 2 valores escritos como número" in "\n".join(result.audit.step_lines())


def test_contract_is_the_payment_detail_formula_over_concept():
    sheet = output_sheet(run(stage_3_output()))
    assert sheet["V2"].value == "DS_PRUEBA"
    formula = sheet["O2"].value
    # La misma fórmula del Detalle de pago, sobre CONCEPTO (columna V) de la misma fila.
    assert formula.startswith('=MID(SUBSTITUTE(MID(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(V2," ","_")')
    assert 'SEARCH("CONTRATO",V2,1),LEN(V2))' in formula
    assert "{" not in formula and "V3" not in formula
    assert "V3" in sheet["O3"].value
    assert sheet["O2"].number_format == "General"


def test_account_is_number_and_program_keeps_its_zeros():
    sheet = output_sheet(run(stage_3_output()))
    assert sheet["S2"].value == 4147 and sheet["S2"].data_type == "n"
    assert sheet["AA2"].value == "0002"   # Con ceros a la izquierda: se copia como texto


def test_fixed_values_are_assigned_to_every_record():
    result = run(stage_3_output())
    sheet = output_sheet(result)
    for row in (2, 3):
        assert sheet[f"W{row}"].value == "FIDUPREVISORA"
        assert sheet[f"AB{row}"].value == 656 and sheet[f"AB{row}"].data_type == "n"
        assert sheet[f"AC{row}"].value == "1" and sheet[f"AC{row}"].number_format == "@"
        assert sheet[f"AE{row}"].value == 0 and sheet[f"AF{row}"].value == 0
    assert sheet["AE2"].number_format == ACCOUNTING_FORMAT
    lines = "\n".join(result.audit.step_lines())
    assert "FIDUCIARIA_QUE_EFECTUO_EL_PAGO = «FIDUPREVISORA», GL = 656, Q_PAGOS = «1»" in lines


def test_funding_source_comes_from_the_subtrust():
    result = run(stage_3_output())
    sheet = output_sheet(result)
    assert sheet["Q2"].value == 1002 and sheet["AG2"].value == "PGN"
    assert "FUENTE_DE_RECURSOS asignada en 2 de 2 registros" in "\n".join(result.audit.step_lines())


def test_funding_source_relation_has_44_subtrusts():
    assert len(FUNDING_SOURCES) == 44
    assert set(FUNDING_SOURCES.values()) == {"PGN", "OTROS"}
    assert FUNDING_SOURCES["2016"] == "OTROS" and FUNDING_SOURCES["2041"] == "PGN"


def test_subtrust_name_comes_from_the_subtrust():
    result = run(stage_3_output())
    sheet = output_sheet(result)
    assert sheet["Q2"].value == 1002
    assert sheet["R2"].value == "PROGRAMAS DE DESARROLLO CON ENFOQUE TERRITORIAL -PDET"
    assert "NOMBRE_SUBFIDEICOMISO_PAGO asignada en 2 de 2 registros" in "\n".join(result.audit.step_lines())


def test_subtrust_names_have_the_same_44_subtrusts_and_no_trailing_spaces():
    assert set(SUBTRUST_NAMES) == set(FUNDING_SOURCES)
    assert all(name == name.strip() for name in SUBTRUST_NAMES.values())
    assert SUBTRUST_NAMES["2024"] == "NIÑEZ Y ADOLESCENCIA ICBF"
    assert SUBTRUST_NAMES["1003"] == SUBTRUST_NAMES["2045"] == "SUSTITUCION"


def test_resources_come_from_the_subtrust():
    result = run(stage_3_output())
    sheet = output_sheet(result)
    assert sheet["Q2"].value == 1002 and sheet["Z2"].value == "PAC JULIO 2026"
    assert "RECURSOS asignada en 2 de 2 registros" in "\n".join(result.audit.step_lines())


def test_resources_relation_has_the_same_44_subtrusts():
    assert set(SUBTRUST_RESOURCES) == set(FUNDING_SOURCES)
    assert SUBTRUST_RESOURCES["2016"] == "CENIT"
    assert SUBTRUST_RESOURCES["2023"] == "VISIÓN AMAZONIA"
    assert SUBTRUST_RESOURCES["2054"] == "CONVENIO 764-26 MEN"


def test_unknown_or_empty_subtrust_leaves_funding_source_empty():
    audit = AuditLog(stage_rules(stage_04_payment_detail))
    audit.step("Asignando FUENTE_DE_RECURSOS")
    detail = pd.DataFrame(
        {"SUBFIDEICOMISO": [2054, "2016", 9999, None], "PROGRAMA": None, "FUENTE_DE_RECURSOS": None}, dtype=object
    )
    relation = next(r for r in SUBTRUST_RELATIONS if r["column"] == "FUENTE_DE_RECURSOS")
    assign_from_subtrust(detail, relation, audit, "PAC JULIO 2026")
    assert list(detail["FUENTE_DE_RECURSOS"]) == ["OTROS", "OTROS", None, None]
    lines = "\n".join(audit.step_lines())
    assert "✗ [TRA-406] 2 registros sin FUENTE_DE_RECURSOS" in lines
    assert "(9999, (vacío))" in lines


def assign_with_programs(column, subtrusts, programs):
    """Aplica la relación de la columna a registros con esos Subfideicomisos y Programas."""
    audit = AuditLog(stage_rules(stage_04_payment_detail))
    audit.step(f"Asignando {column}")
    detail = pd.DataFrame({"SUBFIDEICOMISO": subtrusts, "PROGRAMA": programs, column: None}, dtype=object)
    relation = next(r for r in SUBTRUST_RELATIONS if r["column"] == column)
    assign_from_subtrust(detail, relation, audit, "PAC JULIO 2026")
    return list(detail[column]), "\n".join(audit.step_lines())


def test_program_exception_prevails_over_the_subtrust():
    # 2016 es CENIT / OTROS por Subfideicomiso; 1001 es PAC / PGN.
    subtrusts = [2016, 2016, 1001, 1001, 2016, 2016]
    programs = ["0001", "0002", "0005", "0016", "0003", None]
    resources, lines = assign_with_programs("RECURSOS", subtrusts, programs)
    assert resources == [
        "PAC JULIO 2026", "PAC JULIO 2026", "RENDIMIENTOS", "CLAUSULA DE APREMIO", "CENIT", "CENIT",
    ]
    assert "RECURSOS asignada en 6 de 6 registros (4 por la excepción de PROGRAMA)" in lines
    sources, _ = assign_with_programs("FUENTE_DE_RECURSOS", subtrusts, programs)
    assert sources == ["PGN", "PGN", "OTROS", "OTROS", "OTROS", "OTROS"]


def test_program_exception_fills_records_with_unknown_subtrust():
    resources, lines = assign_with_programs("RECURSOS", [9999, None], ["0005", "0001"])
    assert resources == ["RENDIMIENTOS", "PAC JULIO 2026"]
    assert "✗" not in lines


def test_program_is_compared_with_its_zeros():
    # «1» no es el Programa «0001»: se aplica la relación por Subfideicomiso.
    resources, _ = assign_with_programs("RECURSOS", [2016], ["1"])
    assert resources == ["CENIT"]


def test_program_exception_does_not_change_the_subtrust_name():
    names, _ = assign_with_programs("NOMBRE_SUBFIDEICOMISO_PAGO", [2016], ["0001"])
    assert names == ["PROGRAMAS DE DESARROLLO CON ENFOQUE TERRITORIAL -PDET"]


@pytest.mark.parametrize(
    ("concept", "expected"),
    [
        # Mismos resultados que la fórmula de CONTRATO en Excel.
        ("DS_656-135323-1100622249_303_CONTRATO_303-2026_HONORARIOS", "303"),
        ("DS_656-1_008_CONTRATO_008-2026_PAGO", "008"),
        ("ADR_PROY_PROD_PIDAR_841-2024PAGO_01 AL 31", None),            # Sin «CONTRATO»: #¡VALOR!
        ("656-1_REINTEGRO CONTRATOS_DEL MES", "CONTRATOS"),             # Alfabético
        ("656-1_ARL_MTRA_CONTRATO_-2023-PLANILLA", ""),                 # Vacío
        ("656-1_Contrato_45-2026_X", "Contrato"),                       # SUBSTITUTE distingue mayúsculas
        ("PAGO CONTRATO", None),                                        # Sin «_» después: #¡VALOR!
    ],
)
def test_contract_number_repeats_the_excel_formula(concept, expected):
    assert contract_number(concept) == expected


def test_validity_is_taken_only_when_the_contract_is_a_number():
    audit = AuditLog(stage_rules(stage_04_payment_detail))
    audit.step("Asignando VIGENCIA")
    concepts = [
        "DS_656-160432-830093042_2826_CONTRATO_2826-2025_2do-DESEMBOLSO",   # 2025
        "DS_656-165410-1015427627_218_CONTRATO_218-2026_HONORARIOS",        # 2026
        "DS_656-1_8_CONTRATO_8-2024_PAGO",                                  # 2024
        "DS_656-1_008_CONTRATO_008-2026_PAGO",                              # 2026 (con ceros)
        "ADR_PROY_PROD_PIDAR_841-2024PAGO_01 AL 31",                        # Sin CONTRATO
        "656-1_REINTEGRO CONTRATOS_DEL MES",                                # CONTRATO alfabético
        "DS_1_CONTRATO_77_SIN VIGENCIA",                                    # Número sin la expresión
        None,                                                               # CONCEPTO vacío
    ]
    detail = pd.DataFrame({"CONCEPTO": concepts, "VIGENCIA": None}, dtype=object)
    assign_validity(detail, audit)
    assert list(detail["VIGENCIA"]) == [2025, 2026, 2024, 2026, None, None, None, None]
    audit.finish_step()   # El resumen del paso se escribe al cerrarlo
    lines = "\n".join(audit.step_lines())
    assert "VIGENCIA asignada en 4 de 8 registros; vacía en 3 porque el CONTRATO" in lines
    assert "y en 1 porque CONCEPTO no tiene la expresión CONTRATO_<número>-<vigencia>" in lines


@pytest.mark.parametrize(
    ("concept", "expected"),
    [
        ("656-1_DESPLAZAMIENTO_OCTUBRE", None),           # Es de la regla TRA-416
        ("656-1_Renta_Básica_OCT", "RB"),                 # Sin mayúsculas ni tildes
        ("656-1_PAGO RENTA BASICA OCT", "RB"),           # Con espacio
        ("656-1_RENTA-BASICA", None),                    # «-» no es «_»: no coincide
        ("656-1_SUSTITUCION_ATENCION DIFERENCIAL_X", "ATENCIÓN DIFERENCIAL"),
        ("656-1_ADR_PROY_PROD_PIDAR_841-2024", "PIDAR"),  # Gana el más largo, no PROY_PROD
        ("656-1_ADR__PROY_PROD_PIDAR_841-2024", "PIDAR"),
        ("656-1_PROY_PROD_ABC", "PROVEEDORES"),
        ("656-1_SUSTITUCION_ALISTAMIENTO", "PROVEEDORES"),
        ("656-1_caja menor sept", "CM"),
        ("OFI26-1_DAFP_PROMOTORES_PAGO_1/1", "PROMOTORES"),
        ("OFI26-1_DAPRE_PAGO_1/1", "PROMOTORES"),
        ("OFI26-1_DAFT_PAGO_1/1", None),                  # DAFT no es un término (es DAFP)
        ("656-1_REINTEGRO", None),
        ("", None),
    ],
)
def test_contract_by_concept_finds_the_longest_term(concept, expected):
    assert contract_by_concept(concept) == expected


def test_contract_error_is_replaced_by_the_concept_term():
    audit = AuditLog(stage_rules(stage_04_payment_detail))
    audit.step("Asignando CONTRATO según CONCEPTO")
    formula = ExcelFormula("=1", None)
    concepts = [
        "DS_656-1_303_CONTRATO_303-2026_HONORARIOS",   # La fórmula da 303: no se toca
        "656-1_RENTA_BASICA_OCTUBRE",                  # #¡VALOR! -> RB
        "656-1_REINTEGRO",                             # #¡VALOR! sin término: queda la fórmula
        "656-1_POLIZAS_CONTRATO",                      # #¡VALOR! (sin «_» después) -> POLIZA
    ]
    detail = pd.DataFrame(
        {"_source_file": "ETY.xlsx", "_source_row": [2, 3, 4, 5], "CONCEPTO": concepts, "CONTRATO": formula},
        dtype=object,
    )
    assign_contract_by_concept(detail, audit)
    assert list(detail["CONTRATO"]) == [formula, "RB", formula, "POLIZA"]
    lines = "\n".join(audit.step_lines())
    assert "CONTRATO da #¡VALOR! en 3 de 4 registros; asignado según CONCEPTO en 2" in lines
    assert "✗ [TRA-413] 1 registros siguen con #¡VALOR!" in lines
    changes = [(c.source_row, c.old_value, c.new_value) for c in audit.changes]
    assert changes == [(3, "#¡VALOR!", "RB"), (5, "#¡VALOR!", "POLIZA")]


def test_displacement_is_always_gv_with_empty_validity():
    audit = AuditLog(stage_rules(stage_04_payment_detail))
    audit.step("Asignando CONTRATO a los registros con DESPLAZAMIENTO")
    formula = ExcelFormula("=1", None)
    concepts = [
        "656-1_DESPLAZAMIENTO_OCTUBRE",                         # #¡VALOR! -> GV
        "DS_1_303_CONTRATO_303-2026_Desplazamiento_OCT",        # Con contrato: también GV
        "DS_1_303_CONTRATO_303-2026_HONORARIOS",                # Sin el término: no se toca
    ]
    detail = pd.DataFrame(
        {"_source_file": "ETY.xlsx", "_source_row": [2, 3, 4], "CONCEPTO": concepts,
         "CONTRATO": formula, "VIGENCIA": None},
        dtype=object,
    )
    assign_forced_contract(detail, audit)
    assert list(detail["CONTRATO"]) == ["GV", "GV", formula]
    changes = [(c.source_row, c.old_value, c.new_value, c.rule) for c in audit.changes]
    assert changes == [(2, "#¡VALOR!", "GV", "TRA-416"), (3, "303", "GV", "TRA-416")]
    assert "CONTRATO asignado según CONCEPTO en 2 de 3 registros (1 en los que" in "\n".join(audit.step_lines())
    # TRA-413 no vuelve a tocar los registros con GV, y VIGENCIA queda vacía en ellos
    assign_contract_by_concept(detail, audit)
    assert list(detail["CONTRATO"]) == ["GV", "GV", formula]
    assign_validity(detail, audit)
    assert list(detail["VIGENCIA"]) == [None, None, 2026]


def test_validity_is_empty_without_contract_in_the_concept():
    sheet = output_sheet(run(stage_3_output()))
    assert sheet["V2"].value == "DS_PRUEBA" and sheet["P2"].value is None


def test_contract_2_is_the_payment_detail_formula():
    result = run(stage_3_output())
    sheet = output_sheet(result)
    # La misma fórmula del Detalle de pago (=+CONCATENATE(O2,"-",P2)), en cada fila.
    assert sheet["AD2"].value == '=+CONCATENATE(O2,"-",P2)'
    assert sheet["AD3"].value == '=+CONCATENATE(O3,"-",P3)'
    assert sheet["AD2"].number_format == "General"
    lines = "\n".join(result.audit.step_lines())
    assert lines.index("Asignando VIGENCIA") < lines.index("Calculando CONTRATO_2")


def test_range_is_the_year_the_file_is_generated():
    result = run(stage_3_output())
    sheet = output_sheet(result)
    year = date.today().year
    assert sheet["AH2"].value == year and sheet["AH3"].value == year
    assert sheet["AH2"].data_type == "n"
    assert f"RANGO = {year} (año de generación) en 2 registros" in "\n".join(result.audit.step_lines())


def test_generation_year_is_assigned_to_every_record():
    audit = AuditLog(stage_rules(stage_04_payment_detail))
    audit.step("Asignando RANGO")
    detail = pd.DataFrame({"RANGO": [None, None, None]}, dtype=object)
    assign_generation_year(detail, 2027, audit)
    assert list(detail["RANGO"]) == [2027, 2027, 2027]


def test_payment_type_and_beneficiaries_come_from_the_concept():
    audit = AuditLog(stage_rules(stage_04_payment_detail))
    audit.step("Asignando TIPO_DE_PAGO y NO_BENEFICIARIOS")
    concepts = [
        "OFI26-019809_COMPARECIENTES__PAGO_3/3_BENEF_190_20260326629662",   # MASIVO 190
        "OFI26-019172_Renta Basica__PAGO_5/6_BENEF_4_20260326456492",        # MASIVO 4
        "OFI26-1_PAGO_1/1_BENEF_657_X",                                      # MASIVO 657
        "OFI26-1_PAGO_1/1_BENEF_1_X",                                        # BENEF_1_: INDIVIDUAL 1
        "DS_656-135323-1100622249_303_CONTRATO_303-2026_HONORARIOS",         # INDIVIDUAL 1
        "OFI26-1_BENEF_14",                                                  # Sin «_» final: INDIVIDUAL
        "OFI26-1_benef_14_X",                                                # En minúsculas: INDIVIDUAL
        None,                                                                # CONCEPTO vacío: INDIVIDUAL
    ]
    detail = pd.DataFrame({"CONCEPTO": concepts}, dtype=object)
    assign_payment_type(detail, audit)
    assert list(detail["TIPO_DE_PAGO"]) == ["MASIVO"] * 3 + ["INDIVIDUAL"] * 5
    assert list(detail["NO_BENEFICIARIOS"]) == [190, 4, 657, 1, 1, 1, 1, 1]
    audit.finish_step()
    lines = "\n".join(audit.step_lines())
    assert "TIPO_DE_PAGO: 3 MASIVO (BENEF_<número>_ en CONCEPTO, con más de 1 beneficiario) y 5 INDIVIDUAL" in lines


def test_payment_type_in_the_output():
    sheet = output_sheet(run(stage_3_output()))
    assert sheet["T2"].value == "INDIVIDUAL"
    assert sheet["U2"].value == 1 and sheet["U2"].data_type == "n"


def test_copied_values_take_the_payment_detail_cell_formats():
    sheet = output_sheet(run(stage_3_output()))
    assert sheet["D2"].number_format == DATE_FORMAT
    assert all(sheet[f"{letter}2"].number_format == ACCOUNTING_FORMAT for letter in "EFGHIJ")
    assert sheet["B2"].alignment.horizontal == "center"
    assert sheet["C2"].border.left.style == "thin"
    assert sheet["Q2"].border.left.style == "thin"   # También las columnas vacías


def test_output_has_the_payment_detail_format():
    sheet = output_sheet(run(stage_3_output()))
    header = sheet["A1"]
    assert header.font.b and header.font.name == "Calibri" and header.font.color.rgb[-6:] == "FFFFFF"
    assert header.fill.start_color.rgb[-6:] == "2F75B5"
    assert header.alignment.horizontal == "center" and header.alignment.wrap_text
    assert header.border.bottom.style == "thin"
    # VIGENCIA y PROGRAMA tienen el encabezado verde.
    assert sheet["P1"].fill.start_color.rgb[-6:] == "00B050"
    assert sheet["AA1"].fill.start_color.rgb[-6:] == "00B050"
    assert sheet.row_dimensions[1].height == 58
    assert sheet.column_dimensions["C"].width == OUTPUT_LAYOUT["columns"]["TERCERO"]["width"]
    assert sheet.column_dimensions["V"].width == OUTPUT_LAYOUT["columns"]["CONCEPTO"]["width"]
    # Formatos de celda de la columna completa, para los datos que se agreguen.
    assert sheet.column_dimensions["D"].number_format == DATE_FORMAT
    assert sheet.column_dimensions["E"].number_format == ACCOUNTING_FORMAT
    assert sheet.column_dimensions["AC"].number_format == "@"
    assert sheet.column_dimensions["B"].alignment.horizontal == "center"


PAYMENT_DATE = datetime(2026, 9, 28)


@pytest.mark.parametrize("concept, expected", [
    # Formatos reales de CONCEPTO (DetallePagoEjemploFormato.xlsx).
    ("DS_656-1_303_CONTRATO_303-2026_HONORARIOS PERIODO_14-31-ENERO-2026_SEGÚN AUTORIZACION DE PAGO_20260320723422_0_",
     "Enero de 2026"),
    ("DS656-1_27_CONTRATO_27-2026_HONORARIOS - PERIODO __23 ENE - 31 ENE 2026__SEGÚN AUTORIZACION DE PAGO_2026032",
     "Enero de 2026"),
    ("DS656-1_2_CONTRATO_2-2026_HONORARIOS - PERIODO __DEL 02 AL 28 DE FEBRERO DEL 2026__SEGÚN AUTORIZACION DE PAGO_1",
     "Febrero de 2026"),
    ("DS_656-1_945_CONTRATO_945-2026_HONORARIOS PERIODO_1_febrero_2026 al 28_febrero_2026_SEGÚN AUTORIZACION DE PAGO_1",
     "Febrero de 2026"),
    ("656-1_267_CONTRATO_267-2026_JURIDICO_6_febrero_2026 al 6_marzo_2026_SEGÚN AUTORIZACION DE PAGO_1__factura_BRIS",
     "Febrero a Marzo de 2026"),
    ("DS_656-1_233_CONTRATO_233-2026_HONORARIOS PERIODO_13-ENERO 12-FEBRERO 2026_SEGÚN AUTORIZACION DE PAGO_1",
     "Enero a Febrero de 2026"),
    ("DS656-1_233_CONTRATO_233-2026_HONORARIOS - PERIODO __13 ABR - 12 MAY 2026__SEGÚN AUTORIZACION DE PAGO_1",
     "Abril a Mayo de 2026"),
    ("DS_656-1_267_CONTRATO_267-2026_FAC-BRIS -63_JURIDICO-6-JUNIO-02-JULIO*2026_SEGÚN AUTORIZACION DE PAGO_1",
     "Junio a Julio de 2026"),
    ("656-1_627_CONTRATO_627-2026_JURIDICO_16_marzo_2026 al 30_junio_2026_SEGÚN AUTORIZACION DE PAGO_1", "Marzo a Junio de 2026"),
    ("DS_656-1_421_CONTRATO_421-2026_JURIDICO_16_julio_2026 al 31_julio2026_SEGÚN AUTORIZACION DE PAGO_1", "Julio de 2026"),
    # «PAGO» no es agosto (AGO) y «SEGUNDO -PAGO» no corta el texto antes del periodo.
    ("DS_656-1_386_CONTRATO_386-2026_SEGUNDO -PAGO-JURIDICO-5-JUNIO-AL 30-JULIO-2026_SEGÚN AUTORIZACION DE PAGO_1",
     "Junio a Julio de 2026"),
    ("DS_656-1_621_CONTRATO_621-2026_PAGO N. 1 DEL 35%-JURIDICO-24-31-JULIO-2026_SEGÚN AUTORIZACION DE PAGO_1", "Julio de 2026"),
    # Un día 20 antes del año no se toma como año.
    ("PERIODO __01 ENE - 20 ENE 2025__SEGÚN AUTORIZACION DE PAGO_2026", "Enero de 2025"),
    # Sin año en CONCEPTO: el de FECHA_DE_PAGO.
    ("DS_656-1_816_CONTRATO_816-2026_HONORARIOS PERIODO_1-2-SEPTIEMBRE_SEGÚN AUTORIZACION DE PAGO_20260326437932_0_",
     "Septiembre de 2026"),
    # Abreviatura que no va sola (MAYOR) y meses después de AUTORIZACION: no cuentan.
    ("PAGO MAYOR VALOR_SEGÚN AUTORIZACION DE PAGO_ENERO 2026", None),
    ("OFI26-019809_COMPARECIENTES__PAGO_3/3_BENEF_190_20260326629662", None),
    ("DS656-1_472_CONTRATO_472-2026_HONORARIOS - PERIODO __DEL 01 AL 31 DE MAARZZO DEL 2026__SEGÚN AUTORIZACION", None),
    (None, None),
])
def test_billing_period_comes_from_the_concept(concept, expected):
    assert billing_period(concept, PAYMENT_DATE)[0] == expected


def test_billing_period_year_comes_from_the_payment_date_only_when_missing():
    concept = "HONORARIOS PERIODO_11-31-AGOSTO_SEGÚN AUTORIZACION DE PAGO_20260326497622_0_"
    assert billing_period(concept, datetime(2025, 9, 1)) == ("Agosto de 2025", True)
    assert billing_period(concept, None) == (None, False)
    assert billing_period("PERIODO_1-31-AGOSTO-2026_", datetime(2025, 9, 1)) == ("Agosto de 2026", False)


def test_billing_period_is_assigned_and_logged():
    audit = AuditLog(stage_rules(stage_04_payment_detail))
    audit.step("Asignando PERIODO_DE_COBRO según CONCEPTO")
    detail = pd.DataFrame({
        "CONCEPTO": ["PERIODO_1-28-FEBRERO-2026_", "PERIODO_1-2-SEPTIEMBRE_", "CAJA MENOR", None],
        "FECHA_DE_PAGO": [PAYMENT_DATE] * 4,
    }, dtype=object)
    assign_billing_period(detail, audit)
    assert list(detail["PERIODO_DE_COBRO"]) == ["Febrero de 2026", "Septiembre de 2026", None, None]
    audit.finish_step()
    lines = "\n".join(audit.step_lines())
    assert "PERIODO_DE_COBRO asignado en 2 de 4 registros (1 con el año de FECHA_DE_PAGO" in lines
    assert "[TRA-414] 2 registros sin PERIODO_DE_COBRO" in lines


def test_billing_period_is_text_in_the_output():
    sheet = output_sheet(run(stage_3_output()))
    # El CONCEPTO de prueba (DS_PRUEBA) no menciona meses: la celda queda vacía, sin fórmula.
    assert sheet["Y2"].value is None


def test_resources_take_the_current_pac_written_by_the_user():
    # 1002 es un Subfideicomiso del PAC: toma el PAC vigente que escribe el usuario.
    result = run_stage(
        stage_04_payment_detail, {"ety_processed": [stage_3_output()]},
        parameters={"current_pac": "  PAC NOVIEMBRE   2026 ", **WEEK},
    )
    sheet = output_sheet(result)
    assert sheet["Q2"].value == 1002 and sheet["Z2"].value == "PAC NOVIEMBRE 2026"
    lines = "\n".join(result.audit.step_lines())
    assert "Revisando los parámetros de la etapa" in lines
    assert "PAC vigente: «PAC NOVIEMBRE 2026»" in lines
    # La marca interna nunca llega al archivo de salida.
    values = [cell.value for row in sheet.iter_rows() for cell in row]
    assert "<PAC vigente>" not in values


def test_program_exception_uses_the_current_pac():
    audit = AuditLog(stage_rules(stage_04_payment_detail))
    audit.step("Asignando RECURSOS")
    detail = pd.DataFrame({"SUBFIDEICOMISO": [2016, 2016], "PROGRAMA": ["0001", "0005"], "RECURSOS": None}, dtype=object)
    relation = next(r for r in SUBTRUST_RELATIONS if r["column"] == "RECURSOS")
    assign_from_subtrust(detail, relation, audit, "PAC ENERO 2027")
    assert list(detail["RECURSOS"]) == ["PAC ENERO 2027", "RENDIMIENTOS"]


def test_empty_current_pac_stops_without_results():
    with pytest.raises(StageError) as error:
        run_stage(stage_04_payment_detail, {"ety_processed": [stage_3_output()]}, parameters={"current_pac": "  ", **WEEK})
    assert error.value.problems == ["Escriba el valor de «PAC vigente»."]


def test_unknown_parameter_stops_without_results():
    with pytest.raises(StageError) as error:
        run_stage(stage_04_payment_detail, {"ety_processed": [stage_3_output()]}, parameters={"pac": "PAC 2027", **WEEK})
    assert "El parámetro 'pac' no existe en esta etapa. Parámetros válidos: current_pac, weekly_report." in error.value.problems


def test_weekly_report_takes_the_week_written_by_the_user():
    result = run_stage(
        stage_04_payment_detail, {"ety_processed": [stage_3_output()]}, parameters={"weekly_report": " 0010 "},
    )
    sheet = output_sheet(result)
    column = [c.value for c in sheet[1]].index("INFORME_SEMANAL") + 1
    cells = [row[column - 1] for row in sheet.iter_rows(min_row=2)]
    # Texto, tal como lo escribe el usuario: conserva los ceros a la izquierda.
    assert cells and all(cell.value == "0010" and cell.number_format == "@" for cell in cells)
    lines = "\n".join(result.audit.step_lines())
    assert "Número de la semana (INFORME_SEMANAL): «0010»" in lines
    assert "Asignando INFORME_SEMANAL" in lines


def test_weekly_report_is_required_in_every_run():
    # Sin el número de la semana no se procesa: no tiene valor por defecto.
    with pytest.raises(StageError) as error:
        run_stage(stage_04_payment_detail, {"ety_processed": [stage_3_output()]})
    assert error.value.problems == ["Escriba el valor de «Número de la semana (INFORME_SEMANAL)»."]



# --- Ejecución presupuestal (VAL-401) ---------------------------------------------------

BUDGET_COLUMNS = list(stage_04_payment_detail.INPUTS["budget_execution"]["columns"])


def budget_row(contract, year, source, pending):
    """Registro de la Ejecución presupuestal con contrato, año, fuente y pendiente por pagar."""
    row = dict.fromkeys(BUDGET_COLUMNS)
    row.update({"CONTRATO": contract, "AÑO CONTRATO": year,
                "FUENTE DE RECURSOS FIN_FOR_004": source, "PENDIENTE POR PAGAR": pending})
    return row


def budget_file(rows, columns=None, name="Ejecución Presupuestal.xlsx"):
    columns = columns or BUDGET_COLUMNS
    return make_xlsx([columns, *[[row.get(c) for c in columns] for row in rows]],
                     sheet="Detalle Comprometido", name=name)


def test_budget_execution_is_optional_and_column_is_omitted_without_it():
    result = run(stage_3_output())
    assert [c.value for c in output_sheet(result)[1]] == DETAIL_COLUMNS
    assert "No se cargó la Ejecución presupuestal" in "\n".join(result.audit.step_lines())


def test_budget_execution_with_other_structure_is_rejected():
    columns = [c for c in BUDGET_COLUMNS if c != "PENDIENTE POR PAGAR"]
    with pytest.raises(StageError) as error:
        validate_input(stage_04_payment_detail, "budget_execution", [budget_file([], columns)])
    assert any("EST-003" in p for p in error.value.problems)
    with pytest.raises(StageError):
        run_stage(stage_04_payment_detail,
                  {"ety_processed": [stage_3_output()], "budget_execution": [budget_file([], columns)]},
                  parameters=WEEK)


def test_budget_execution_headers_with_line_breaks_are_accepted():
    columns = [c.replace("Fecha CDP ", "Fecha CDP\n ") for c in BUDGET_COLUMNS]
    data = validate_input(stage_04_payment_detail, "budget_execution",
                          [budget_file([budget_row(1, 2017, "PGN", 0)], columns)])
    assert len(data) == 1


def test_budget_sources_are_distinct_pending_sources_of_the_contract_and_year():
    audit = AuditLog(stage_rules(stage_04_payment_detail))
    audit.step("Buscando las fuentes de recursos")
    detail = pd.DataFrame({
        "CONCEPTO": [
            "DS_1_303_CONTRATO_303-2026_HONORARIOS",   # Dos fuentes (PGN se repite)
            "DS_1_008_CONTRATO_008-2025_PAGO",         # Con ceros; el año viene como texto; un solo registro
            "DS_1_77_CONTRATO_77-2026_PAGO",           # Solo con pendiente 0 o negativo: no se encuentra
            "DS_1_303_CONTRATO_303-2024_PAGO",         # Mismo contrato, otro año: no se encuentra
            "656-1_DESPLAZAMIENTO_OCT",                # Sin contrato numérico
            "DS_1_303_CONTRATO_303-2026_DESPLAZAMIENTO",  # CONTRATO GV (TRA-416): sin contrato numérico
        ],
        "CONTRATO": None,
        "VIGENCIA": [2026, 2025, 2026, 2024, None, 2026],
    }, dtype=object)
    detail["_source_file"], detail["_source_row"] = "ety.xlsx", [2, 3, 4, 5, 6, 7]
    budget = pd.DataFrame([
        budget_row(303.0, 2026.0, "PGN", 100.0),
        budget_row(303.0, 2026.0, "FONDO PAZ (CONVENIO 736-2022)", 5.0),
        budget_row(303.0, 2026.0, "PGN", 1.0),
        budget_row(303.0, 2026.0, "OTROS", 0.0),          # Pendiente 0: no cuenta
        budget_row(303.0, 2025.0, "KFW", 10.0),           # Otro año
        budget_row(8.0, "2025", "PGN", 10.0),
        budget_row(77.0, 2026.0, "PGN", 0.0),
        budget_row(77.0, 2026.0, "OTROS", -5.0),          # Negativo: no cuenta
    ], dtype=object)
    detail = add_budget_sources(detail, budget, audit)
    assert list(detail["FUENTES_EJECUCION_PRESUPUESTAL"]) == [
        "PGN, FONDO PAZ (CONVENIO 736-2022)", "PGN", None, None, None, None,
    ]
    audit.finish_step()
    lines = "\n".join(audit.step_lines())
    assert "asignada en 2 de 6 registros; vacía en 2 cuyo contrato no tiene registros" in lines
    assert "y en 2 sin CONTRATO numérico o sin VIGENCIA" in lines
    assert "1 registros con más de una fuente de recursos" in lines and "(1 contratos: 303-2026)" in lines


def test_penalty_clauses_source_is_included_whatever_the_pending_amount():
    audit = AuditLog(stage_rules(stage_04_payment_detail))
    audit.step("Buscando las fuentes de recursos")
    detail = pd.DataFrame({
        "CONCEPTO": ["DS_1_303_CONTRATO_303-2026_PAGO", "DS_1_40_CONTRATO_40-2026_PAGO"],
        "CONTRATO": None,
        "VIGENCIA": [2026, 2026],
    }, dtype=object)
    detail["_source_file"], detail["_source_row"] = "ety.xlsx", [2, 3]
    budget = pd.DataFrame([
        budget_row(303.0, 2026.0, "PGN", 100.0),
        budget_row(303.0, 2026.0, "CLAUSULAS DE APREMIO", 0.0),     # Pendiente 0: sí cuenta
        budget_row(303.0, 2026.0, "OTROS", 0.0),                    # Pendiente 0: no cuenta
        budget_row(40.0, 2026.0, " Cláusulas de  apremio ", None),  # Vacío, con tildes y espacios
        budget_row(40.0, 2025.0, "CLAUSULAS DE APREMIO", 0.0),      # Otro año: no cuenta
    ], dtype=object)
    detail = add_budget_sources(detail, budget, audit)
    assert list(detail["FUENTES_EJECUCION_PRESUPUESTAL"]) == ["PGN, CLAUSULAS DE APREMIO", "Cláusulas de apremio"]


def test_budget_sources_column_is_added_at_the_right():
    budget = budget_file([budget_row(1, 2026, "PGN", 10)])
    result = run_stage(stage_04_payment_detail,
                       {"ety_processed": [stage_3_output()], "budget_execution": [budget]},
                       parameters=WEEK)
    assert [c.value for c in output_sheet(result)[1]] == [*DETAIL_COLUMNS, "FUENTES_EJECUCION_PRESUPUESTAL"]
    assert result.output_file_name == "ETY_sept_E04_procesado.xlsx"


# Columnas de las Entradas contables del ejemplo (A a Z), con las dos que se usan (L y X).
ENTRIES_COLUMNS = [
    "UN", "Nombre Negocio", "Asiento", "F Asnto", "Sec", "Nº Línea", "Contab", "Año", "Periodo",
    "Cuenta", "Cuenta Alt", "Descripción Cuenta Alternativa", "Dpto", "UExpl", "Producto", "Cd Fnd",
    "Cuenta Bancaria", "Subfideicomiso", "Terceros", "Identificación", "Nombre", "Proy", "Impte",
    "Ref", "Descr Línea", "Más Info",
]


def entries_file(rows, columns=None, title_rows=5, name="ENTRADAS_CONTABLES_GL_CONTB-1.xlsx"):
    """Entradas contables con `title_rows` filas de título antes de los encabezados; cada
    registro es (Ref, Descripción Cuenta Alternativa)."""
    columns = columns or ENTRIES_COLUMNS
    records = []
    for ref, description in rows:
        record = dict.fromkeys(columns, "x")
        record.update({"Ref": ref, "Descripción Cuenta Alternativa": description})
        records.append([record.get(c) for c in columns])
    return make_xlsx([columns, *records], sheet="sheet1", header_row=title_rows + 1, name=name)


def test_accounting_entries_are_optional_and_column_is_omitted_without_them():
    result = run(stage_3_output())
    assert "MULTAS_ENTRADAS_CONTABLES" not in [c.value for c in output_sheet(result)[1]]
    assert "No se cargaron las Entradas contables" in "\n".join(result.audit.step_lines())


@pytest.mark.parametrize("title_rows", [0, 5, 9])
def test_accounting_entries_headers_are_found_in_any_row(title_rows):
    data = validate_input(stage_04_payment_detail, "accounting_entries",
                          [entries_file([("00161172", "MULTAS Y MORA")], title_rows=title_rows)])
    assert list(data["Ref"]) == ["00161172"]


def test_accounting_entries_without_used_columns_are_rejected():
    for missing in ("Ref", "Descripción Cuenta Alternativa"):
        columns = [c for c in ENTRIES_COLUMNS if c != missing]
        with pytest.raises(StageError) as error:
            validate_input(stage_04_payment_detail, "accounting_entries", [entries_file([], columns)])
        assert any("EST-003" in p for p in error.value.problems)


def test_penalties_mark_vouchers_with_fines_and_mora():
    audit = AuditLog(stage_rules(stage_04_payment_detail))
    audit.step("Buscando las multas")
    detail = pd.DataFrame({"COMPROBANTE": [
        "656-00161172",   # «MULTAS Y MORA» con otras mayúsculas y espacios
        "656-161173",     # Sin ceros a la izquierda; en Ref, con ceros
        "656-00161174",   # Otra descripción de multas: no cuenta
        "656-00161175",   # «MULTAS Y MORA» en otro comprobante: no está
        None,
    ]}, dtype=object)
    detail["_source_file"], detail["_source_row"] = "ety.xlsx", [2, 3, 4, 5, 6]
    entries = pd.DataFrame({
        "Ref": ["00161172", "00161173", "00161174", "1322-2023", "00161175", None],
        "Descripción Cuenta Alternativa": [
            " multas y  Mora ", "MULTAS Y MORA", "MULTAS Y SANCIONES PROCESOS", "MULTAS Y MORA",
            "APOYO ECONOMICO", "MULTAS Y MORA",
        ],
    }, dtype=object)
    detail = add_penalties(detail, entries, audit)
    assert list(detail["MULTAS_ENTRADAS_CONTABLES"]) == ["MULTAS Y MORA", "MULTAS Y MORA", None, None, None]
    audit.finish_step()
    lines = "\n".join(audit.step_lines())
    assert "marcada en 2 de 5 registros (3 comprobantes con MULTAS Y MORA" in lines
    assert "[VAL-402] 2 registros" in lines and "656-00161172, 656-161173" in lines
    assert any(a.item.rule == "VAL-402" for a in audit.actions)


def test_penalties_column_is_added_at_the_right():
    ety = stage_3_output()
    voucher = output_sheet(run(ety))["M2"].value   # COMPROBANTE del primer registro: 656-...
    ety.seek(0)
    entries = entries_file([(voucher.removeprefix("656-"), "MULTAS Y MORA")])
    result = run_stage(stage_04_payment_detail,
                       {"ety_processed": [ety], "accounting_entries": [entries]}, parameters=WEEK)
    sheet = output_sheet(result)
    assert [c.value for c in sheet[1]] == [*DETAIL_COLUMNS, "MULTAS_ENTRADAS_CONTABLES"]
    assert sheet.cell(2, len(DETAIL_COLUMNS) + 1).value == "MULTAS Y MORA"
    assert sheet.cell(3, len(DETAIL_COLUMNS) + 1).value is None
    assert "encabezados en la fila 6" in "\n".join(result.audit.step_lines())


def test_penalties_column_goes_after_budget_sources():
    files = {
        "ety_processed": [stage_3_output()],
        "budget_execution": [budget_file([budget_row(1, 2026, "PGN", 10)])],
        "accounting_entries": [entries_file([("1", "MULTAS Y MORA")])],
    }
    result = run_stage(stage_04_payment_detail, files, parameters=WEEK)
    assert [c.value for c in output_sheet(result)[1]][-3:] == [
        "RANGO", "FUENTES_EJECUCION_PRESUPUESTAL", "MULTAS_ENTRADAS_CONTABLES",
    ]
