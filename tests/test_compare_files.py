"""Pruebas del comparador de valores de dos archivos (compare_files.py)."""

from datetime import datetime

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

import compare_files
from compare_files import CompareError, compare_files as compare, main


def save(path, sheets):
    """Crea un .xlsx con {hoja: filas} y devuelve su ruta."""
    workbook = Workbook()
    workbook.remove(workbook.active)
    for title, rows in sheets.items():
        sheet = workbook.create_sheet(title)
        for row in rows:
            sheet.append(row)
    workbook.save(path)
    return path


def run(tmp_path, original, new, **options):
    """Compara dos hojas y devuelve (tipo, celda original, celda nuevo) de cada diferencia."""
    first = save(tmp_path / "a.xlsx", {"Datos": original})
    second = save(tmp_path / "b.xlsx", {"Datos": new})
    differences, _ = compare(first, second, **options)
    return [(d.kind, d.original_cell, d.new_cell) for d in differences]


def test_reports_the_exact_cell_of_each_difference(tmp_path):
    original = [["Concepto", "Valor", "Nota"], ["Uno", 10, None], ["Dos", 20, "x"], ["Tres", "5", "Sí"]]
    new = [["Concepto", "Valor", "Nota"], ["Uno", 11, 0], ["Dos", 20, None], ["Tres", 5, "SI "]]
    assert run(tmp_path, original, new) == [
        ("Número o fecha distinto", "B2", "B2"),
        ("Valor que solo está en el nuevo", "C2", "C2"),
        ("Valor que falta en el nuevo", "C3", "C3"),
        ("Tipo de dato distinto", "B4", "B4"),
        ("Solo cambian espacios, mayúsculas o tildes", "C4", "C4"),
    ]


def test_a_missing_row_does_not_shift_the_rest(tmp_path):
    original = [["A", 1], ["B", 2], ["C", 3], ["D", 4]]
    new = [["A", 1], ["C", 3], ["D", 5]]
    assert run(tmp_path, original, new) == [
        ("Fila que falta en el nuevo", "A2:B2", ""),
        ("Número o fecha distinto", "B4", "B3"),
    ]
    assert len(run(tmp_path, original, new, by_position=True)) == 6


def test_pairs_the_most_similar_rows_of_a_changed_block(tmp_path):
    """Falta una fila y, justo al lado, otra cambió un texto."""
    original = [["Inicio", 0, 0], ["Se va", 1, 2], ["Convenio 2824", 30, 40], ["Fin", 0, 0]]
    new = [["Inicio", 0, 0], ["Convenio 2428", 30, 40], ["Fin", 0, 0]]
    assert run(tmp_path, original, new) == [
        ("Fila que falta en el nuevo", "A2:C2", ""),
        ("Texto distinto", "A3", "A2"),
    ]


def test_tolerance_and_decimal_noise(tmp_path):
    assert run(tmp_path, [["A", 0.1 + 0.2]], [["A", 0.3]]) == []
    assert len(run(tmp_path, [["A", 100.01]], [["A", 100]])) == 1
    assert run(tmp_path, [["A", 100.01]], [["A", 100]], tolerance=0.05) == []


def test_ignores_styles_number_formats_and_covered_cells(tmp_path):
    first = save(tmp_path / "a.xlsx", {"Datos": [["Título", "tapado"], [datetime(2026, 10, 31), 1]]})
    second = save(tmp_path / "b.xlsx", {"Datos": [["Título", None], [46326, 1]]})
    workbook = load_workbook(first)
    sheet = workbook.active
    sheet["B2"].fill = PatternFill("solid", fgColor="FF0000")
    sheet.merge_cells("A1:B1")
    # openpyxl borra el valor tapado al combinar; Excel puede conservarlo.
    sheet._cells[1, 2] = type(sheet["A1"])(sheet, row=1, column=2, value="tapado")
    workbook.save(first)
    assert compare(first, second)[0] == []


def test_excel_errors_are_not_empty_cells(tmp_path):
    differences = run(tmp_path, [["A", 1], ["B", "#N/A"]], [["A", 1], ["B", None]])
    assert differences == [("Valor que falta en el nuevo", "B2", "B2")]


def test_warns_about_formulas_without_a_saved_result(tmp_path):
    path = save(tmp_path / "a.xlsx", {"Datos": [["A", "=1+1"]]})
    differences, notices = compare(path, path)
    assert differences == []
    assert len(notices) == 2 and "1 fórmulas sin resultado" in notices[0]


def test_matches_sheets_by_name(tmp_path):
    rows = [["A"]]
    first = save(tmp_path / "a.xlsx", {"PPO 2022-2026": rows, "Dealle POA - PPO": rows, "POA 2019": rows})
    second = save(tmp_path / "b.xlsx", {"POA 2020": rows, "ppo 2022 - 2026": rows, "Detalle POA - PPO": rows})
    kinds = [(d.kind, d.original_sheet, d.new_sheet) for d in compare(first, second)[0]]
    assert kinds == [
        ("Hoja que falta en el nuevo", "POA 2019", ""),
        ("Hoja que solo está en el nuevo", "", "POA 2020"),
    ]
    assert compare(first, second, sheet_pairs={"POA 2019": "POA 2020"})[0] == []
    with pytest.raises(CompareError, match="no existe en el archivo nuevo"):
        compare(first, second, sheet_pairs={"POA 2019": "Otra"})


def test_command_line_codes_and_report(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(compare_files, "OUTPUT_DIR", tmp_path / "output")
    first = save(tmp_path / "a.xlsx", {"Datos": [["A", 1234567.5]]})
    second = save(tmp_path / "b.xlsx", {"Datos": [["A", 2]]})
    assert main([str(first), str(first)]) == 0
    assert main([str(first), str(tmp_path / "no_existe.xlsx")]) == 2
    assert main([str(first), str(second)]) == 1
    assert "B1  Número o fecha distinto: 1.234.567,5 → 2" in capsys.readouterr().out
    assert main([str(first), str(second)]) == 1  # No sobrescribe el primer reporte
    assert (tmp_path / "output" / "b_diferencias_1.xlsx").exists()
    report = load_workbook(tmp_path / "output" / "b_diferencias.xlsx").active
    assert [cell.value for cell in report[2]] == [
        "Datos", "B1", "Datos", "B1", "Número o fecha distinto", 1234567.5, 2,
    ]
