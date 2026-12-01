"""Etapa 5 - Ejecución de los PPO."""

from stages.stage_05_ppo_execution import config
from stages.stage_05_ppo_execution.process import process

NAME = "Etapa 5 - Ejecución de los PPO"
DESCRIPTION = (
    "Genera los archivos con la información de la ejecución de los PPO. "
    "Etapa en construcción: sus entradas y reglas se agregarán cuando se especifiquen."
)
INPUTS = config.INPUTS
RULES = config.RULES

__all__ = ["NAME", "DESCRIPTION", "INPUTS", "RULES", "process"]
