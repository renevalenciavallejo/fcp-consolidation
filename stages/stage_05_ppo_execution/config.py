"""Configuración de la Etapa 5 - Ejecución de los PPO. Solo datos.

Análisis y decisiones de negocio en ANALISIS_GENERACION_SUBCUENTAS.md.
"""

# Entradas que necesita la etapa.
INPUTS = {
    # Ejecución global: 5 archivos, uno por año (2018 a 2021) y uno para el periodo 2022-2030,
    # cargados en un solo campo. Cada archivo trae una pestaña por subcuenta.
    "ppo_global": {
        "label": "Ejecución global de los PPO (2018 a 2022-2030)",  # Texto que ve el usuario
        "multiple": True,       # Los 5 archivos van en el mismo campo
        "required": True,
        "sheet": None,
        "header_row": 1,
        "columns": None,        # Las pestañas no son tablas: se copian completas
        # La etapa recibe los libros completos (valores y formato de cada pestaña), no una tabla.
        "workbook": True,
        # Al cargar, solo se verifica que abran, con la lectura rápida: abrir los libros con su
        # formato tarda unos segundos y se hace al procesar.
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

# Valores que el usuario escribe al procesar.
PARAMETERS = {
    "prepared_by": {
        "label": "Elaboró",
        "default": "",
        "help": "Nombre de quien elabora los archivos. Se escribe en «Elaboró:» de cada pestaña.",
    },
}

# Fecha de corte en el nombre de los archivos globales: mes en letras, día y año
# («Ejecución POA 2018 - OCTUBRE-31-26»). Los 5 archivos deben tener la misma.
CUT_OFF_DATE_PATTERN = r"([A-Za-zÁÉÍÓÚáéíóú]+)-(\d{1,2})-(\d{2}|\d{4})\b"

# Formato de la fecha de corte en el nombre de los archivos generados (31-10-26), en strftime.
FILE_DATE_FORMAT = "%d-%m-%y"

# Rótulo de la fecha de reporte en las pestañas de periodo («FECHA DE REPORTE : 30/09/2026»,
# en 2018 «Fecha reporte: 30-09-2026»), y fecha dentro de ese texto, que se cambia por la de corte.
REPORT_DATE_LABEL = r"fecha\s+(de\s+)?reporte"
REPORT_DATE_VALUE = r"\d{1,2}([/-])\d{1,2}\1\d{2,4}"

# Rótulo de la firma de quien elabora («Elaboró:  Nombre»): se cambia el nombre que lo sigue.
PREPARED_BY_LABEL = r"(Elabor[oó]\s*:\s*)"

# Rótulo de la fila de totales de la tabla («TOTAL», «TOTALES»), en las primeras columnas.
# La tabla termina en la última columna con encabezado por encima de esa fila; lo que está a la
# derecha son sumas sueltas que no se copian (R2a).
TOTAL_ROW_LABEL = r"\s*TOTAL"
TOTAL_ROW_COLUMNS = 3   # Columnas A a C

# Fila con que termina el detalle de apropiación («TOTAL RECURSOS APROPIACIÓN»; en 2018, «TOTAL
# RECURSOS ASIGNADOS»), en las columnas A a C. Debajo, el global trae una validación (total del
# detalle menos recursos asignados) que no se copia (LIM-503).
CONTROL_ROW_LABEL = r"\s*TOTAL\s+RECURSOS"

# Una validación con valor absoluto menor que este se considera 0 (diferencias de redondeo).
CONTROL_TOLERANCE = 1

# Ancho que toma una columna oculta con ancho 0 al mostrarla (TRA-506); con ancho 0 seguiría sin verse.
SHOWN_COLUMN_WIDTH = 13

# Los valores negativos más cercanos a 0 que este límite (centavos) se escriben como 0.
NEGATIVE_CENTS_LIMIT = -1

# Formato de los encabezados de las pestañas que se crean vacías.
EMPTY_SHEET_HEADER = {"bold": True, "fill": "D9D9D9", "width": 18}

# Reglas propias de la etapa (serie 50x).
RULES = {
    "TRA-501": "Cada pestaña de periodo de una subcuenta es la copia de la pestaña de la subcuenta en el archivo global del periodo: solo valores, con su formato.",
    "LIM-501": "Las sumas sueltas a la derecha de la tabla no se copian.",
    "LIM-503": "La validación debajo de «TOTAL RECURSOS APROPIACIÓN» (total del detalle menos recursos asignados) no se copia; si no es 0, el log y el aviso final la muestran para revisarla.",
    "LIM-502": "Los valores negativos de centavos (entre -1 y 0) se escriben como 0.",
    "TRA-502": "La fecha de reporte de cada pestaña es la fecha de corte de los archivos globales.",
    "TRA-503": "En «Elaboró:» va el nombre que escribe el usuario al procesar.",
    "TRA-504": "Las pestañas sin fuente (no están en los archivos globales) se crean vacías, solo con sus encabezados, para completarlas a mano.",
    "TRA-506": "Todas las columnas de las pestañas copiadas quedan visibles, aunque estén ocultas en el archivo global.",
    "TRA-505": "Cada subcuenta queda en su archivo «POA-PPO <subcuenta> <dd-mm-aa>» o «PPO <subcuenta> <dd-mm-aa>»; todos se entregan juntos en un ZIP.",
}

# Orden en que se aplican las reglas, para mostrarlas al usuario.
APPLIED_RULES = ["EST-001", "EST-007", "TRA-501", "LIM-501", "LIM-503", "LIM-502", "TRA-502", "TRA-503", "TRA-506", "TRA-504", "TRA-505"]

# Encabezados de las pestañas que todavía no tienen fuente (R12): la herramienta las crea
# vacías, solo con estas filas, para que el usuario las complete. Tomados del ejemplo de octubre
# de 2026. Cada fila es una lista de celdas desde la columna A; None = celda vacía.
EMPTY_SHEETS = {
    # Detalle de compromisos: estructura común (24 columnas)
    "DETAIL": [
        [
            "ITEM", "ID SOLICITUD", "TERCERO", "IDENTIFICACION", "CONTRATO", "AÑO CONTRATO",
            "DDP (FIDUCOLDEX)", "CDP (FCP 2018)", "Fecha CDP\n (FCP 2018)", "CDP (FCP 2019)",
            "Fecha CDP\n (FCP 2019)", "RESOLUCION", "SUBCUENTA", "ORIGEN RECURSOS",
            "DETALLE OTROS RECURSOS", "POA-PPO", "VIGENCIA RECURSOS", "LÍNEA DE ACCIÓN",
            "ACTIVIDAD", "META",
            "Corresponde al 15% de los recursos del Impuesto al Carbono según Ley 1955 de 2019 - Artículo 10?",
            "TOTAL COMPROMETIDO - TOTAL CON CDP", "TOTAL PAGADO", "PENDIENTE POR PAGAR",
        ],
    ],
    # Detalle de compromisos con «POA-PPO (2)» y «TOTAL COMPROMETIDO» (ANT (2) y BID PRESTAMO)
    "DETAIL_POA_PPO_2": [
        [
            "ITEM", "ID SOLICITUD", "TERCERO", "IDENTIFICACION", "CONTRATO", "AÑO CONTRATO",
            "DDP (FIDUCOLDEX)", "CDP (FCP 2018)", "Fecha CDP\n (FCP 2018)", "CDP (FCP 2019)",
            "Fecha CDP\n (FCP 2019)", "RESOLUCION", "SUBCUENTA", "ORIGEN RECURSOS",
            "DETALLE OTROS RECURSOS", "POA-PPO (2)", "VIGENCIA RECURSOS", "LÍNEA DE ACCIÓN",
            "ACTIVIDAD", "META",
            "Corresponde al 15% de los recursos del Impuesto al Carbono según Ley 1955 de 2019 - Artículo 10?",
            "TOTAL COMPROMETIDO", "TOTAL PAGADO", "PENDIENTE POR PAGAR",
        ],
    ],
    # Detalle de compromisos con CRP de 2019 (SUSTITUCION)
    "DETAIL_CRP_2019": [
        [
            "ITEM", "ID SOLICITUD", "TERCERO", "IDENTIFICACION", "CONTRATO", "AÑO CONTRATO",
            "DDP (FIDUCOLDEX)", "CDP (FCP 2018)", "Fecha CDP\n (FCP 2018)", "CDP (FCP 2019)",
            "Fecha CDP\n (FCP 2019)", "CRP (FCP 2019)", "Fecha CRP\n (FCP 2019)", "RESOLUCION",
            "SUBCUENTA", "ORIGEN RECURSOS", "DETALLE OTROS RECURSOS", "POA-PPO",
            "VIGENCIA RECURSOS", "LÍNEA DE ACCIÓN", "ACTIVIDAD", "META",
            "Corresponde al 15% de los recursos del Impuesto al Carbono según Ley 1955 de 2019 - Artículo 10?",
            "TOTAL COMPROMETIDO - TOTAL CON CDP", "TOTAL PAGADO", "PENDIENTE POR PAGAR",
        ],
    ],
    # Detalle de compromisos sin la columna SUBCUENTA (23 columnas)
    "DETAIL_NO_SUBACCOUNT": [
        [
            "ITEM", "ID SOLICITUD", "TERCERO", "IDENTIFICACION", "CONTRATO", "AÑO CONTRATO",
            "DDP (FIDUCOLDEX)", "CDP (FCP 2018)", "Fecha CDP\n (FCP 2018)", "CDP (FCP 2019)",
            "Fecha CDP\n (FCP 2019)", "RESOLUCION", "ORIGEN RECURSOS", "DETALLE OTROS RECURSOS",
            "POA-PPO", "VIGENCIA RECURSOS", "LÍNEA DE ACCIÓN", "ACTIVIDAD", "META",
            "Corresponde al 15% de los recursos del Impuesto al Carbono según Ley 1955 de 2019 - Artículo 10?",
            "TOTAL COMPROMETIDO - TOTAL CON CDP", "TOTAL PAGADO", "PENDIENTE POR PAGAR",
        ],
    ],
    # Detalle de compromisos con CRP de 2018 y 2019, sin SUBCUENTA (VISION AMAZONIA)
    "DETAIL_CRP": [
        [
            "ITEM", "ID SOLICITUD", "TERCERO", "IDENTIFICACION", "CONTRATO", "AÑO CONTRATO",
            "DDP (FIDUCOLDEX)", "CDP (FCP 2018)", "Fecha CDP\n (FCP 2018)", "CRP (FCP 2018)",
            "Fecha CRP\n (FCP 2018)", "CDP (FCP 2019)", "Fecha CDP\n (FCP 2019)", "CRP (FCP 2019)",
            "Fecha CRP\n (FCP 2019)", "RESOLUCION", "ORIGEN RECURSOS", "DETALLE OTROS RECURSOS",
            "POA-PPO", "VIGENCIA RECURSOS", "LÍNEA DE ACCIÓN", "ACTIVIDAD", "META",
            "Corresponde al 15% de los recursos del Impuesto al Carbono según Ley 1955 de 2019 - Artículo 10?",
            "TOTAL COMPROMETIDO - TOTAL CON CDP", "TOTAL PAGADO", "PENDIENTE POR PAGAR",
        ],
    ],
    # Detalle de pagos de PDET
    "PAYMENTS_PDET": [
        [
            "IDENTIFICACIÓN", "TERCERO", "FECHA DE PAGO", "CONTRATO", "VIGENCIA", "CONCEPTO",
            "VR. BRUTO",
        ],
    ],
    # Detalle de pagos de SUSTITUCION
    "PAYMENTS_SUBSTITUTION": [
        [
            "IDENTIFICACIÓN", "TERCERO", "FECHA DE PAGO", "CONTRATO", "VIGENCIA", "VR. BRUTO",
            "CDP", "MES", "AÑO", "VOUCHER", "CONCEPTO", "CRP", "FECHA",
        ],
    ],
    # Detalle de pagos de ADR
    "PAYMENTS_ADR": [
        [
            "IDENTIFICACIÓN", "TERCERO", "FECHA DE PAGO", "CONCEPTO", "COMPROBANTE", "CDP",
            "VR. BRUTO",
        ],
    ],
    # Detalle de pagos de SERVICIO SOCIAL PARA LA PAZ (sin la tabla dinámica de al lado)
    "PAYMENTS_SOCIAL_SERVICE": [
        [
            "IDENTIFICACIÓN", "TERCERO", "FECHA DE PAGO", "VR. BRUTO", "CONTRATO", "VIGENCIA",
            "Nombre Subfideicomiso Pago", "TIPO DE PAGO", "No. Beneficiarios", "CONCEPTO",
            "RECURSOS", "AÑO DE EJECUCION", "MES DE EJECUCION",
        ],
    ],
    # Ejecución por resolución (SUSTITUCION): dos filas de encabezado
    "RESOLUTIONS": [
        [
            "Acto Administrativo", None, "Fecha Incorporación", "Fuente de Recursos",
            "Asignacion de Recursos", "Comprometido", "Con CDP", "Disponible", "Pagado",
        ],
        [
            "Resolución", "Fecha",
        ],
    ],
    # Otros recursos (SUSTITUCION)
    "OTHER_RESOURCES": [
        [
            "Descripción Otros Recursos", "Asignacion de Recursos", "Comprometido", "Con CDP",
            "Disponible", "Pagado",
        ],
    ],
    # Rendimientos financieros por convenio (SERVICIO SOCIAL PARA LA PAZ): dos filas de encabezado
    "RETURNS": [
        [
            "RENDIMIENTOS FINANCIEROS", None, None,
            "RENDIMIENTOS FINANCIEROS  CONVENIO MEN 1566-2025", None, None, None,
            "RENDIMIENTOS FINANCIEROS CONVENIO DAFP 1675-2025", None, None, None,
            "RENDIMIENTOS FINANCIEROS CONVENIO MEN 764-2026", None, None, None,
            "RENDIMIENTOS FINANCIEROS PGN",
        ],
        [
            "Periodo", "Valor", None, "Periodo", "Valor", "Fecha de giro", None, "Periodo",
            "Valor", "Fecha de giro", None, "Periodo", "Valor", "Fecha de giro", None, "Periodo",
            "Valor",
        ],
    ],
    # Variación del disponible (SERVICIO SOCIAL PARA LA PAZ)
    "AVAILABLE_VARIATION": [
        [
            "CEDULA / NIT", "CONTRATISTA", "DESCRIPCION", "N° CONTRATO", "AÑO", "No. CDP",
            "SUBCUENTA", "VALOR", "OBSERVACIONES", "FUENTE DE RECURSOS", "POA - PPO",
            "VIGENCIA DE RECURSOS", "LÍNEA", "META",
        ],
    ],
}

# Subcuentas: un archivo por cada una, con sus pestañas en este orden.
#   prefix: comienzo del nombre del archivo («POA-PPO» si tiene POA de 2018 a 2020, si no «PPO»).
#   sheets: pestañas del archivo. Una pestaña de periodo es la copia de una pestaña de un archivo
#     global: (nombre de la pestaña, periodo del archivo global, pestaña del archivo global).
#     Una pestaña sin fuente se crea vacía: (nombre de la pestaña, None, estructura de EMPTY_SHEETS).
# Para agregar una subcuenta, se agrega aquí su entrada.
SUBACCOUNTS = {
    "ANT (2)": {
        "prefix": "POA-PPO",
        "sheets": [
            ("POA 2019", "2019", "ANT2"),
            ("POA 2020", "2020", "ANT2"),
            ("PPO 2021", "2021", "ANT2"),
            ("PPO 2022 - 2028", "2022-2030", "ANT2"),
            ("Detalle POA - PPO", None, "DETAIL_POA_PPO_2"),
        ],
    },
    "BID FACILIDAD": {
        "prefix": "POA-PPO",
        "sheets": [
            ("POA 2019", "2019", "BID FACILIDAD"),
            ("POA 2020", "2020", "BID FACILIDAD"),
            ("PPO 2021", "2021", "BID FACILIDAD"),
            ("PPO 2022 - 2025", "2022-2030", "BID FACILIDAD"),
            ("Detalle POA - PPO", None, "DETAIL"),
        ],
    },
    "BID PRESTAMO": {
        "prefix": "POA-PPO",
        "sheets": [
            ("POA 2019", "2019", "BID PRESTAMO"),
            ("POA 2020", "2020", "BID PRESTAMO"),
            ("PPO 2021", "2021", "BID PRESTAMO"),
            ("PPO 2022 - 2026", "2022-2030", "BID PRESTAMO"),
            ("Detalle POA - PPO", None, "DETAIL_POA_PPO_2"),
        ],
    },
    "IMPLEMENTACION": {
        "prefix": "POA-PPO",
        "sheets": [
            ("POA 2018", "2018", "IMPLEMENTACION"),
            ("POA 2019", "2019", "IMPLEMENTACION"),
            ("POA 2020", "2020", "IMPLEMENTACION"),
            ("PPO 2021", "2021", "IMPLEMENTACION"),
            ("PPO 2022 - 2026", "2022-2030", "IMPLEMENTACIÓN"),
            ("Detalle POA - PPO", None, "DETAIL"),
        ],
    },
    "PDET": {
        "prefix": "POA-PPO",
        "sheets": [
            ("POA 2018", "2018", "PDET"),
            ("POA 2019", "2019", "PDET"),
            ("POA 2020", "2020", "PDET"),
            ("PPO 2021", "2021", "PDET"),
            ("PPO 2022 - 2025", "2022-2030", "PDET"),
            ("PPO 2023 - 2026", "2022-2030", "PDET (2)"),
            ("Detalle POA - PPO", None, "DETAIL"),
            ("Detalle Pagos", None, "PAYMENTS_PDET"),
        ],
    },
    "PRIMERA INFANCIA ICBF": {
        "prefix": "POA-PPO",
        "sheets": [
            ("POA 2018", "2018", "PRIMERA INFANCIA"),
            ("POA 2019", "2019", "PRIMERA INFANCIA"),
            ("POA 2020", "2020", "PRIMERA INFANCIA"),
            ("PPO 2021", "2021", "PRIMERA INFANCIA"),
            ("PPO 2022 - 2027", "2022-2030", "PRIMERA INFANCIA"),
            ("Detalle PPO", None, "DETAIL"),
        ],
    },
    "REINCORPORACION": {
        "prefix": "POA-PPO",
        "sheets": [
            ("POA 2018", "2018", "REINCORPORACIÓN"),
            ("POA 2019", "2019", "REINCORPORACIÓN"),
            ("POA 2020", "2020", "REINCORPORACIÓN"),
            ("PPO 2021", "2021", "REINCORPORACIÓN"),
            ("PPO 2022 - 2026", "2022-2030", "REINCORPORACIÓN"),
            ("Detalle POA - PPO", None, "DETAIL"),
        ],
    },
    "SUSTITUCION": {
        "prefix": "POA-PPO",
        "sheets": [
            ("POA 2018", "2018", "SUSTITUCION "),
            ("POA 2019", "2019", "SUSTITUCION"),
            ("POA 2020", "2020", "SUSTITUCION"),
            ("PPO 2021", "2021", "SUSTITUCION"),
            ("PPO 2022 - 2026", "2022-2030", "SUSTITUCION"),
            ("PPO 2024 - 2030", "2022-2030", "SUSTITUCION (2)"),
            ("Detalle POA - PPO", None, "DETAIL_CRP_2019"),
            ("Detalle Pagos", None, "PAYMENTS_SUBSTITUTION"),
            ("Ejecución x Resolución", None, "RESOLUTIONS"),
            ("Otros Recursos", None, "OTHER_RESOURCES"),
        ],
    },
    "TEJIENDO PAZ - FUNCIONAMIENTO": {
        "prefix": "POA-PPO",
        "sheets": [
            ("POA 2018", "2018", "FUNCIONAMIENTO"),
            ("POA 2019", "2019", "FUNCIONAMIENTO"),
            ("POA 2020", "2020", "FUNCIONAMIENTO"),
            ("PPO 2021", "2021", "FUNCIONAMIENTO"),
            ("PPO 2022 - 2030", "2022-2030", "FUNCIONAMIENTO"),
            ("Detalle POA - PPO", None, "DETAIL"),
        ],
    },
    "ACCIONES COMUNITARIAS Y RESTAURATIVAS": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2025 - 2026", "2022-2030", "ACCIONES COMUNITARIAS Y RESTAUR"),
            ("Detalle PPO", None, "DETAIL"),
        ],
    },
    "ADR": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2024 - 2027", "2022-2030", "ADR"),
            ("Detalle PPO", None, "DETAIL"),
            ("Detalle Pagos", None, "PAYMENTS_ADR"),
        ],
    },
    "ADS": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2021", "2021", "ADS"),
            ("PPO 2022 - 2028", "2022-2030", "ADS"),
            ("Detalle PPO", None, "DETAIL"),
        ],
    },
    "AECID-ART COL-039-B": {
        "prefix": "PPO",
        "sheets": [
            ("AECID-ART COL-039-B", "2022-2030", "AECID-ART COL-039-B"),
        ],
    },
    "AFD": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2022 - 2025", "2022-2030", "AFD"),
            ("Detalle PPO", None, "DETAIL"),
        ],
    },
    "ATENCIÓN INTEGRAL DE LAS VICTIMAS": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2024 - 2027", "2022-2030", "ATENCION INTEGRAL DE VICTIMAS"),
            ("Detalle PPO", None, "DETAIL"),
        ],
    },
    "CATASTRO MULTIPROPOSITO": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2022 - 2026", "2022-2030", "CATASTRO"),
            ("Detalle PPO", None, "DETAIL"),
        ],
    },
    "HERENCIA COLOMBIA": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2021", "2021", "HER COL"),
            ("PPO 2022 - 2028", "2022-2030", "HECO"),
            ("Detalle PPO", None, "DETAIL_NO_SUBACCOUNT"),
        ],
    },
    "KFW": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2021", "2021", "KFW"),
            ("PPO 2022 - 2026", "2022-2030", "KFW"),
            ("Detalle PPO", None, "DETAIL"),
        ],
    },
    "KFW FASE 2 Y 3": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2025 - 2026", "2022-2030", "KFW FASE 2 Y 3 - ART"),
        ],
    },
    "MIN AGRICULTURA Y DESARROLLO RURAL": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2024 - 2026", "2022-2030", "MINISTERIO DE AGRICULTURA Y DES"),
            ("Detalle PPO", None, "DETAIL"),
        ],
    },
    "MINISTERIO DE TRABAJO": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2025 - 2026", "2022-2030", "MINISTERIO DE TRABAJO"),
            ("Detalle PPO", None, "DETAIL"),
        ],
    },
    "NIÑEZ Y ADOLESCENCIA ICBF": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2021", "2021", "NIÑEZ Y ADOLESCENCIA"),
            ("PPO 2022 - 2026", "2022-2030", "NIÑEZ Y ADOLESCENCIA"),
            ("Detalle PPO", None, "DETAIL"),
        ],
    },
    "SERVICIO SOCIAL PARA LA PAZ": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2024 - 2028", "2022-2030", "SERVICIO SOCIAL PARA LA PAZ"),
            ("Detalle PPO", None, "DETAIL"),
            ("RENDIMIENTOS", None, "RETURNS"),
            ("DETALLE PAGOS", None, "PAYMENTS_SOCIAL_SERVICE"),
            ("Variacion Disponible", None, "AVAILABLE_VARIATION"),
        ],
    },
    "VISION AMAZONIA": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2021", "2021", "VISION AMAZONIA"),
            ("PPO 2022 - 2026", "2022-2030", "VISION AMAZONIA"),
            ("Detalle PPO", None, "DETAIL_CRP"),
        ],
    },
    "ZONA ZEII CATATUMBO - CATASTRO": {
        "prefix": "PPO",
        "sheets": [
            ("PPO 2021 - 2025", "2021", "CATATUMBO - CATASTRO"),
            ("Detalle PPO", None, "DETAIL_NO_SUBACCOUNT"),
        ],
    },
}
