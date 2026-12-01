"""Lógica de la Etapa 5 - Ejecución de los PPO.

Etapa vacía: todavía no tiene reglas. Se agregarán aquí, una función por regla y en
el orden de ESPECIFICACION.md, a medida que se especifiquen.
"""

import pandas as pd

from core.audit import AuditLog


def process(inputs: dict[str, pd.DataFrame], audit: AuditLog) -> pd.DataFrame:
    audit.step("Procesando la etapa")
    audit.note("La etapa todavía no tiene reglas: se agregarán cuando se especifiquen")
    # Sin reglas no hay datos que generar; el archivo de salida queda vacío por ahora.
    return inputs["ppo_global"]
