"""Configuración de la Etapa 5 - Ejecución de los PPO. Solo datos."""

# Entradas que necesita la etapa.
INPUTS = {
    # Ejecución global del año: 5 archivos, uno por año (2018 a 2021) y uno para el periodo
    # 2022-2030, cargados en un solo campo. Cada archivo trae una pestaña por subcuenta.
    "ppo_global": {
        "label": "Ejecución global de los PPO (2018 a 2022-2030)",  # Texto que ve el usuario
        "multiple": True,       # Los 5 archivos van en el mismo campo
        "required": True,
        "sheet": None,          # Tiene una pestaña por subcuenta; su lectura se definirá al especificarla
        "header_row": 1,
        "columns": None,        # None = estructura todavía sin especificar
        # Lectura rápida: son libros grandes, con muchas pestañas. Con openpyxl, solo abrir cada
        # archivo tardaba varios segundos (se lee el libro completo); con la lectura rápida, una fracción.
        "fast_read": True,
        # Cada periodo se reconoce por su nombre de archivo, porque las pestañas tienen formatos
        # distintos y no es seguro leer el año del contenido. Se busca «POA» o «PPO» seguido del
        # periodo, sin distinguir mayúsculas, por ejemplo «Ejecución POA 2018 - NOVIEMBRE-30-26»
        # o «Ejecución PPO 2022 - 2030 - NOVIEMBRE-30-26». Así no se confunde con la fecha de corte
        # que va al final del nombre. (\s* = espacios opcionales; \b = fin de la palabra.)
        "expected_files_title": "Periodo",
        "expected_files": {
            "2018": r"\b(POA|PPO)\s*2018\b",
            "2019": r"\b(POA|PPO)\s*2019\b",
            "2020": r"\b(POA|PPO)\s*2020\b",
            "2021": r"\b(POA|PPO)\s*2021\b",
            "2022-2030": r"\b(POA|PPO)\s*2022\s*-\s*2030\b",
        },
    },
}

# Reglas propias de la etapa (serie 50x): se agregarán a medida que se especifiquen.
RULES: dict[str, str] = {}
