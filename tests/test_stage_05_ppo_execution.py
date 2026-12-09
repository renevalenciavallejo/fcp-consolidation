"""Pruebas de la Etapa 5 - Ejecución de los PPO (por ahora, sin reglas)."""

import pytest

from core.runner import StageError, expected_file_matches, run_stage
from core.stage import input_specs
from stages import STAGES, stage_04_payment_detail, stage_05_ppo_execution
from tests.helpers import make_xlsx

# Nombres reales de los 5 archivos de la ejecución global.
GLOBAL_NAMES = [
    "Ejecución POA 2018 - NOVIEMBRE-30-26.xlsx",
    "Ejecución POA 2019 - NOVIEMBRE-30-26.xlsx",
    "Ejecución POA 2020 - NOVIEMBRE-30-26.xlsx",
    "Ejecución PPO 2021 - NOVIEMBRE-30-26.xlsx",
    "Ejecución PPO 2022 - 2030 - NOVIEMBRE-30-26.xlsx",
]


def global_files(names: list[str] = GLOBAL_NAMES) -> list:
    """Un archivo por nombre, con dos pestañas (subcuentas) cada uno."""
    return [
        make_xlsx([["A"], [1]], sheet="Subcuenta 1", name=name, extra_sheets={"Subcuenta 2": [["A"], [2]]})
        for name in names
    ]


def all_files(global_names: list[str] = GLOBAL_NAMES) -> dict:
    return {"ppo_global": global_files(global_names)}


def matches(names: list[str]) -> list[tuple[str, str, bool]]:
    spec = input_specs(stage_05_ppo_execution)[0]
    return [(m.expected, m.file_name, m.ok) for m in expected_file_matches(spec, global_files(names))]


def test_stage_is_registered_after_stage_4():
    assert STAGES[3:5] == [stage_04_payment_detail, stage_05_ppo_execution]


def test_global_files_are_the_only_input():
    # Los archivos de las subcuentas del mes anterior no se cargan: todo lo que aportaban
    # (pestañas, nombres, encabezados) se declara en la configuración.
    specs = input_specs(stage_05_ppo_execution)
    assert [s.key for s in specs] == ["ppo_global"]
    spec = specs[0]
    assert spec.key == "ppo_global" and spec.multiple and spec.required
    assert list(spec.expected_files) == ["2018", "2019", "2020", "2021", "2022-2030"]


def test_each_global_file_is_recognized_by_its_name():
    assert matches(GLOBAL_NAMES) == [
        ("2018", GLOBAL_NAMES[0], True),
        ("2019", GLOBAL_NAMES[1], True),
        ("2020", GLOBAL_NAMES[2], True),
        ("2021", GLOBAL_NAMES[3], True),
        ("2022-2030", GLOBAL_NAMES[4], True),
    ]


def test_cut_off_date_in_the_name_does_not_change_the_period():
    # La fecha de corte con el año completo (2020) no debe confundirse con el periodo.
    name = "Ejecución POA 2018 - NOVIEMBRE-30-2020.xlsx"
    assert ("2018", name, True) in matches([name])


def test_missing_repeated_and_unknown_files_are_marked():
    names = [GLOBAL_NAMES[0], GLOBAL_NAMES[0].replace("30-26", "30-26 (1)"), "Ejecucion 2019.xlsx"]
    rows = matches(names)
    assert ("2018", names[0], False) in rows and ("2018", names[1], False) in rows
    assert ("2019", "", False) in rows
    assert ("", "Ejecucion 2019.xlsx", False) in rows


def test_processes_the_five_files():
    result = run_stage(stage_05_ppo_execution, all_files())
    # Con varios archivos en la entrada principal no hay un único nombre original.
    assert result.output_file_name == "ppo_execution_E05_procesado.xlsx"
    assert result.output_bytes and result.log_bytes


def test_stops_if_a_period_is_missing():
    with pytest.raises(StageError) as error:
        run_stage(stage_05_ppo_execution, all_files(GLOBAL_NAMES[:4]))
    assert any("falta el archivo de periodo 2022-2030" in p for p in error.value.problems)

