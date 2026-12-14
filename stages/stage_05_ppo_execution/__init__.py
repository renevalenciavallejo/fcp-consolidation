"""Etapa 5 - Ejecución de los PPO."""

from stages.stage_05_ppo_execution import config
from stages.stage_05_ppo_execution.process import process, result_notice

NAME = "Etapa 5 - Ejecución de los PPO"
DESCRIPTION = (
    "Genera un archivo por subcuenta con la ejecución de sus PPO, copiando cada pestaña de "
    "periodo desde los archivos globales. Las pestañas que todavía no tienen fuente se crean "
    "vacías, solo con sus encabezados. Los archivos se descargan juntos en un ZIP."
)
INPUTS = config.INPUTS
RULES = config.RULES
APPLIED_RULES = config.APPLIED_RULES
PARAMETERS = config.PARAMETERS
RESULT_NOTICE = result_notice

__all__ = ["NAME", "DESCRIPTION", "INPUTS", "RULES", "APPLIED_RULES", "PARAMETERS", "RESULT_NOTICE", "process"]
