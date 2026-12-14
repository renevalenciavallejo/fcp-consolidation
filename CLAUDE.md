# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

# Lineamientos – Herramienta de procesamiento de archivos Excel (FCP)

> Documento de referencia para el desarrollo de la herramienta. Complementa `ContextoProyectoFCP.md` (documento del proyecto, no está en el repositorio).

## 0. Estado actual y comandos

- La arquitectura base está construida (`core/`, `app.py`, `cli.py`, pruebas). No inventar etapas ni reglas; esperar la `ESPECIFICACION.md` de cada una.
- Etapas registradas: `stage_01_ety_cleaning` (Limpieza del reporte ETY). Un reporte por procesamiento, cualquier nombre de hoja, orden de columnas obligatorio. Implementados: validación de estructura, eliminación de las filas de título (1 a 3) conversión a moneda de las columnas E a J eliminación de las filas «Distribución Caja» (LIM-101) columna Diferencia con fórmula de Excel (TRA-101), orden por Comprobante (TRA-102), eliminación de los comprobantes con VR. BRUTO en 0 entre los registros con Diferencia 0 (LIM-102), eliminación de duplicados por Comprobante con Diferencia 0 (DUP-101/102, casos 2.1–2.4; FECHA DE PAGO, Asiento, LNP y Nº Sec Doc no se comparan) comprobantes que siguen repetidos como Advertencia (VAL-101, al final de la depuración), Más Info que contiene «REPR» (reprogramación, escrita completa o con el código) como Advertencia en esa celda (VAL-103, después de la VAL-101; `REPROGRAMMING_TERMS` de `config.py`) y Cuenta que no corresponde a su Subfideicomiso, o falta alguno de los dos, como Error en la celda de Cuenta (VAL-102, último paso; relación en `SUBTRUST_ACCOUNTS` de `config.py`, por los 4 últimos dígitos). Los demás pasos se agregan a medida que se especifican en su `ESPECIFICACION.md`.
- `stage_02_payment_reconciliation` (Conciliación de pagos): recibe el archivo procesado en la Etapa 1 (primera hoja, encabezados en la fila 1, las 25 columnas en orden, con Diferencia en la K) y, con la entrada por fecha `treasury_reports`, un informe de pago de Tesorería por cada fecha distinta de FECHA DE PAGO (todos obligatorios; las fechas vacías se ignoran). De cada informe lee la hoja `Pagos` (exige F Ejec y UN, acepta las demás columnas), toma solo los registros con UN AP656 (LIM-201, solo se cuentan en el log) y verifica que su F Ejec sea la fecha del campo donde se cargó; si no, se detiene sin generar resultados (VAL-201). Luego, en memoria, deja un registro por Comprobante en cada informe (DUP-201, descartados en Acciones) e informa el total de Impt Bruto por informe y general en el log de ejecución (TRA-201). Compara el total de Impt Bruto de cada informe con el de VR. BRUTO del ETY de la misma FECHA DE PAGO (VAL-202, al centavo; si no coincide se avisa con ✗, sin detener) e identifica los comprobantes del ETY de cada fecha que no están en su informe (VAL-203, hallazgo Error en el registro del ETY, sin detener). Al final, solo al Procesar, elimina del ETY los registros sin Programa cuyo Más Info contiene «REN-RENDIMIENTOS», «Pago de ReteICA», «rendimientos bancarios», «RETEICA», «Retefuente» o «Estampillas» (LIM-202; antes era la LIM-103 de la Etapa 1, pero los informes de pago también traen esos pagos y deben conciliarse primero; la Etapa 1 los conserva sin marcarlos). Cada informe se valida y analiza apenas se carga (`INPUT_ANALYSIS`): debajo de su cargador aparece la información calculada (verde si los totales coinciden con el ETY, roja si no) o el error, y abajo, en pestañas, el log de carga y sus acciones. Las reglas de conciliación se agregan a medida que se especifican.
- `stage_03_ap_voucher_validation` (Cruce con el AP Voucher): recibe el archivo procesado en la Etapa 2 (primera hoja, encabezados en la fila 1, las mismas 25 columnas en orden; advierte si el nombre no contiene `E02_procesado`) y el archivo AP Voucher (primera hoja; los encabezados cambian de fila según la exportación, 1, 8 o 20, así que se buscan con `header_row: "auto"` y las filas anteriores son de título; exige Comprobante, Estado Cierre y Acción y acepta las demás columnas, unas 113, algunas repetidas). En memoria toma los comprobantes únicos del AP Voucher con Estado Cierre «Cerrado» (VAL-301) y con Acción «Cancelado» (VAL-302) y señala como Advertencia cada registro del ETY con uno de esos comprobantes (log con ✗ y la lista, Acciones con las filas del AP Voucher); en la salida, el Comprobante se resalta con el color de la regla (`RULE_FILLS`: naranja claro y gris claro), distinto al amarillo de las advertencias generales. El ETY sale sin cambios. Al cargarlos, el ETY y el AP Voucher solo se validan en su estructura (se muestra solo si hay errores); los comprobantes se buscan al procesar, y al terminar una notificación de información (`RESULT_NOTICE`) lista los encontrados y el color de cada caso. El AP Voucher se lee con la lectura rápida (`fast_read`): con el real (10 MB, 21.000 filas) la validación al cargar tarda unos 1,6 s y Procesar unos 1,8 s.
- `stage_04_payment_detail` (Integración al Detalle de pago): recibe el archivo procesado en la Etapa 3 (primera hoja, encabezados en la fila 1, las mismas 25 columnas en orden; advierte si el nombre no contiene `E03_procesado`), que se valida en su estructura al cargarlo. Procesar genera un archivo con la estructura y el formato del Detalle de pago (TRA-401): 34 columnas, hoja `Hoja1`, encabezados azules (verdes en VIGENCIA y PROGRAMA), anchos y formatos de celda, declarados en `OUTPUT_LAYOUT` de su `config.py` (tomados de `DetallePagoEjemploFormato.xlsx`, que no se versiona porque tiene datos reales). Debajo de los encabezados copia, fila por fila, 12 columnas del ETY a su columna destino (`COLUMN_MAPPING`, TRA-402: Identificación, Tercero Principal, FECHA DE PAGO, VR. BRUTO a VR. TASAS, Importe → VR_NETO, Asiento, Comprobante → COMPROBANTE con el prefijo «656-» de `VALUE_PREFIXES` Nº Sec Doc → NO_SEC_DOC, Más Info → CONCEPTO, Subfideicomiso → SUBFIDEICOMISO, Cuenta → CUENTA y Programa → PROGRAMA); asigna los valores fijos de `FIXED_VALUES` (TRA-405: FIDUPREVISORA, GL 656, Q_PAGOS «1», AMORTIZACION_ANTICIPO y MULTA 0); RANGO con el año de generación del archivo (`GENERATION_YEAR_COLUMN`, TRA-411); INFORME_SEMANAL con el número de la semana que el usuario escribe en cada procesamiento (parámetro `weekly_report`, con `remember: False`: no se guarda en `parametros.json`; se escribe como texto para conservar los ceros, 0010; TRA-415); TIPO_DE_PAGO y NO_BENEFICIARIOS según CONCEPTO (TRA-412: con `BENEF_<número>_`, MASIVO y ese número; si no la tiene o es `BENEF_1_`, INDIVIDUAL y 1); PERIODO_DE_COBRO según los meses de CONCEPTO, calculado en Python y escrito como texto (TRA-414: «Febrero de 2026» o «Febrero a Marzo de 2026», con el año que sigue al último mes o el de FECHA_DE_PAGO; sin mes, vacío y ✗ en el log; `billing_period` en process.py, datos en `MONTHS` y `PERIOD_*` de `config.py`); asigna, según el SUBFIDEICOMISO, NOMBRE_SUBFIDEICOMISO_PAGO (`SUBTRUST_NAMES`, TRA-407), RECURSOS (`SUBTRUST_RESOURCES`, TRA-408; el PAC vigente lo escribe el usuario en el campo «PAC vigente», parámetro `current_pac` de `PARAMETERS`, y reemplaza la marca `CURRENT_PAC` de las relaciones) y FUENTE_DE_RECURSOS (PGN u OTROS, `FUNDING_SOURCES`, TRA-406), en el orden de `SUBTRUST_RELATIONS`; en RECURSOS y FUENTE_DE_RECURSOS prevalece la excepción por PROGRAMA si el Programa es 0001, 0002, 0005 o 0016 (`PROGRAM_RESOURCES` y `PROGRAM_FUNDING_SOURCES`, comparado con sus ceros) ( si no está o está vacío, la celda queda vacía y el log lo indica con ✗); luego escribe las columnas de `FORMULA_COLUMNS`, cada una con una fórmula de Excel por fila: VALIDACION, con la fórmula de Diferencia (TRA-403; el valor de Diferencia no queda guardado en el archivo), y CONTRATO, con la fórmula del Detalle de pago sobre CONCEPTO (TRA-404); si CONCEPTO contiene DESPLAZAMIENTO, CONTRATO es siempre GV aunque la fórmula encuentre un contrato (TRA-416, `FORCED_CONTRACT_BY_CONCEPT`; VIGENCIA queda vacía); en los demás, donde esa fórmula da #¡VALOR!, CONTRATO toma el valor del término de `CONTRACT_BY_CONCEPT` que contenga CONCEPTO (TRA-413: sin mayúsculas ni tildes, conservando «_» y espacios; gana el término más largo; sin término se deja la fórmula y el log lo indica con ✗); al final, VIGENCIA (TRA-409): si el CONTRATO es un número, la vigencia de la expresión CONTRATO_<número>-<vigencia> de CONCEPTO, como número; si no, vacía. El resultado de CONTRATO se obtiene repitiendo la fórmula en `contract_number` (process.py), que hay que actualizar si cambia la fórmula; `contract_result` le aplica antes la TRA-416. Después, las fórmulas de `FORMULA_COLUMNS_AFTER_VALIDITY`: CONTRATO_2, que une CONTRATO y VIGENCIA (`=+CONCATENATE(O2,"-",P2)`, TRA-410). Al final, si se cargó la entrada opcional `budget_execution` (Ejecución presupuestal: primera hoja, encabezados en la fila 1, las 33 columnas del archivo de referencia en orden, `fast_read`; se valida al cargarla y si falla no se puede procesar), la columna nueva FUENTES_EJECUCION_PRESUPUESTAL, a la derecha de RANGO, toma los nombres distintos de las fuentes (FUENTE DE RECURSOS FIN_FOR_004, separadas por coma, sin el número de registros) de los registros del mismo CONTRATO (el de `contract_result`, si es numérico) y AÑO CONTRATO = VIGENCIA con PENDIENTE POR PAGAR mayor que 0 (salvo las fuentes de `ALWAYS_INCLUDED_SOURCES`, CLAUSULAS DE APREMIO, que se incluyen sin importar el pendiente), aunque haya uno solo (VAL-401; vacía si no se encuentran, solo conteo en el log; los contratos con más de una fuente se listan con ✗). Sin el archivo la columna no se agrega (`OPTIONAL_COLUMNS` de `config.py`). Después, si se cargó la entrada opcional `accounting_entries` (Entradas contables del GL: primera hoja, `header_row: "auto"` porque las filas de título cambian, en el ejemplo encabezados en la fila 6; exige Ref y Descripción Cuenta Alternativa y acepta las demás, `fast_read`), la columna nueva MULTAS_ENTRADAS_CONTABLES, a la derecha de todas, dice «MULTAS Y MORA» en los registros cuyo COMPROBANTE (sin «656-» ni ceros a la izquierda) aparece en Ref en una entrada con esa descripción (`PENALTY_DESCRIPTIONS`, comparada con `comparable_text`; VAL-402; los comprobantes marcados se listan con ✗ en el log). Las demás quedan vacías. IDENTIFICACION, SUBFIDEICOMISO y CUENTA se escriben como número (`NUMBER_COLUMNS`; solo dígitos sin ceros a la izquierda, los demás quedan como texto). Con `OUTPUT_LAYOUT`, el formato de número de la columna destino prevalece sobre los formatos por defecto (fechas y moneda).
- `stage_05_ppo_execution` (Ejecución de los PPO): recibe en un solo campo (`ppo_global`, entrada `workbook`) los 5 archivos de la ejecución global: 2018, 2019, 2020, 2021 y 2022-2030, cada uno con una pestaña por subcuenta, reconocidos por su nombre (`expected_files`: «POA» o «PPO» seguido del periodo) y con la misma fecha de corte al final del nombre (si no, se detiene). Segunda entrada obligatoria `b2_budget`: el B2 de presupuesto revisado (hoja `BASE`, encabezados en la fila 1, 28 columnas declaradas, `allow_extra_columns`, `ignore_unnamed_columns`, `fast_read`). Parámetro `prepared_by` («Elaboró»). Genera un archivo por subcuenta de `SUBACCOUNTS` (`config.py`; 25, con sus pestañas en orden y la pestaña global de cada periodo) y los entrega en un ZIP (`process` devuelve `{nombre: Workbook}`). Cada pestaña de periodo es la copia de la pestaña global (TRA-501, `core.writer.copy_sheet`: valores, formato, tema de colores y paneles inmovilizados del global; los paneles salen de `xSplit`/`ySplit`, no de `freeze_panes`, que en un archivo de Excel da la posición del scroll) hasta la última columna de la tabla (LIM-501: sin las sumas sueltas a la derecha; la tabla termina en la última columna con encabezado de texto encima de la primera fila TOTAL), sin la validación de debajo de la última fila «TOTAL RECURSOS…» (LIM-503: total del detalle menos recursos asignados; si no da 0, ✗ en el log y en el aviso final), con los centavos negativos en 0 (LIM-502), la fecha de reporte = fecha de corte (TRA-502; antes, las celdas de `BLANK_CELLS` de `config.py` se dejan en blanco, LIM-504: hoy solo R3 de POA 2020 en TEJIENDO PAZ, una fecha de reporte antigua que no cumple función) y el nombre de «Elaboró» (TRA-503), con todas las columnas visibles (TRA-506: las ocultas en el global se muestran; las filas ocultas se conservan); el detalle de compromisos (estructuras de `DETAIL_SHEETS`) son los registros de BASE cuya SUBCUENTA es `base_subaccount` de la subcuenta, en el orden de BASE, con las columnas de su estructura de `EMPTY_SHEETS` (columna de BASE de cada una en `DETAIL_SOURCE_COLUMNS`; TRA-507) con el formato de `DETAIL_LAYOUT` (el de los detalles de octubre; el estilo se aplica a la primera celda de cada columna y se copia `_style` a las demás, por velocidad) y la fila TOTAL con valores (TRA-508); las demás pestañas sin fuente se crean vacías con los encabezados de `EMPTY_SHEETS` y la que falta en un global, vacía y con ✗ (TRA-504); nombres «POA-PPO|PPO <subcuenta> <dd-mm-aa>.xlsx» (TRA-505). `RESULT_NOTICE` lista las pestañas vacías y las validaciones distintas de 0. Solo se generan las subcuentas activas (las del ejemplo de octubre); las demás de BASE se cuentan en el log. Con el ejemplo de octubre tarda cerca de un minuto (la mayor parte, guardar los archivos). Análisis en `ANALISIS_GENERACION_SUBCUENTAS.md`.
- `tests/stage_99_fake/` es una etapa ficticia que **solo** sirve para probar el núcleo. No registrarla en `STAGES`.

```bash
uv sync                                   # Instalar/actualizar el entorno
uv run streamlit run app.py               # Abrir la interfaz
uv run pytest                             # Todas las pruebas
uv run pytest tests/test_cleaning.py      # Un archivo
uv run pytest tests/test_cleaning.py::test_parse_number   # Una prueba
uv run python cli.py --stage 1 --input area_reports "ruta/a.xlsx" "ruta/b.xlsx"
uv run compare_files.py "ruta/original.xlsx" "ruta/nuevo.xlsx"   # Compara los valores de dos archivos (script independiente, sin core)
```

## 1. Propósito

Aplicación local e independiente, con interfaz web en Streamlit, que procesa por etapas los archivos de Excel del proceso de consolidación del informe de ejecución presupuestal y financiera del FCP.

En cada ciclo el usuario elige una etapa y carga uno o varios archivos (según la etapa). La herramienta:

1. Valida que cada archivo tenga la estructura esperada.
2. Aplica automáticamente las tareas estandarizadas (limpieza, duplicados, formatos, validaciones, consolidación, transformaciones).
3. Genera un **archivo nuevo** con los cambios y un **archivo de log** con todos los cambios y hallazgos.
4. Nunca modifica los archivos originales.

El usuario revisa el log, hace las tareas manuales y carga el resultado en la siguiente etapa.

## 2. Principios

- **Incremental:** se automatiza una etapa a la vez. Cada etapa debe funcionar por sí sola.
- **Trazabilidad total:** todo cambio, eliminación o hallazgo queda en el log. Si no está en el log, no debió pasar.
- **Originales intactos:** los archivos de entrada solo se leen.
- **Simplicidad:** el mantenedor tiene conocimientos básicos de Python. Se prefiere código obvio sobre código ingenioso.
- **Independencia:** sin Power BI, sin bases de datos, sin servicios en la nube. Todo se ejecuta localmente en el equipo del usuario.
- **Multiplataforma:** debe funcionar igual en Windows y macOS.

## 3. Tecnologías

| Uso                                       | Tecnología                         |
| ----------------------------------------- | ---------------------------------- |
| Lenguaje                                  | Python 3.14                        |
| Gestión de Python, entorno y dependencias | uv (`pyproject.toml` + `uv.lock`)  |
| Interfaz de usuario                       | Streamlit (ejecución local)        |
| Manejo de datos                           | pandas                             |
| Lectura/escritura Excel                   | openpyxl (y python-calamine para la lectura rápida de archivos de apoyo grandes) |
| Pruebas                                   | pytest (dependencia de desarrollo) |
| Control de versiones                      | git                                |

Reglas:

- **No usar pip, `requirements.txt` ni `venv` manual.** Todo se gestiona con uv (`uv sync`, `uv add <paquete>`, `uv add --dev <paquete>`, `uv run ...`).
- La versión de Python se fija en `.python-version` (3.14). uv la instala automáticamente si el equipo no la tiene.
- El proyecto es una aplicación, no un paquete (`[tool.uv] package = false`). Los módulos se importan desde la raíz (`core`, `stages`); pytest lo permite con `pythonpath = ["."]`.
- `uv.lock` se versiona en git para que todos los equipos usen exactamente las mismas versiones.
- No agregar dependencias nuevas sin justificarlo y consultarlo antes.
- Usar `pathlib` para rutas. Prohibido concatenar rutas como texto.
- Usar siempre codificación UTF-8.
- No usar comandos ni librerías específicas de un sistema operativo.
- Formato soportado en v1: `.xlsx`.

## 4. Arquitectura

Tres capas, con dependencias en un solo sentido: `interfaces → core/stages`.

1. **Interfaces**
   - `app.py` (Streamlit): interfaz principal del usuario.
   - `cli.py` (línea de comandos, no interactiva): para pruebas y uso avanzado.
   - Ninguna interfaz contiene lógica de negocio. Solo reciben archivos, llaman al ejecutor y muestran o entregan resultados.
2. **Ejecutor (`core/runner.py`)**: `run_stage(stage, files, progress)` orquesta el flujo estándar de cualquier etapa (sección 5) y `save_result` guarda los resultados en `output/` (solo lo usa la CLI).
3. **Etapas (`stages/stage_NN_<name>/`)**: solo contienen las reglas de negocio de esa etapa y su configuración.

**El núcleo trabaja en memoria.** El ejecutor recibe archivos (`BytesIO`, archivos cargados en Streamlit o rutas) y devuelve un `StageResult` con el archivo de salida y el log como `bytes`. Cada interfaz decide qué hacer con ellos. Los problemas de estructura se lanzan como `StageError` (con la lista `problems` en español); cualquier otra excepción es un error técnico (sección 8.4).

### 4.1 Estructura de carpetas

```
fcp-consolidation/
├── app.py / cli.py            # Interfaces
├── compare_files.py           # Utilidad aparte e independiente (no importa core; dependencias en su encabezado PEP 723): compara los valores de dos .xlsx
├── .streamlit/config.toml     # Configuración local de Streamlit (ver 9.2)
├── start_windows.bat / start_mac.command   # Doble clic para iniciar
├── README.md / CHANGELOG.md
├── core/
│   ├── settings.py            # Versión (leída de pyproject.toml), carpetas, colores, formatos, severidades
│   ├── rules.py               # Catálogo de reglas comunes (EST, LIM, TIP, DUP)
│   ├── stage.py               # InputSpec y lectura del contrato de una etapa
│   ├── runner.py              # Flujo estándar de una etapa
│   ├── reader.py              # Lectura de Excel y validación de estructura
│   ├── writer.py              # Archivo de salida y formato común de tablas
│   ├── audit.py               # Clase AuditLog
│   ├── log_report.py          # Excel de log y RunSummary
│   ├── cleaning.py            # Funciones reutilizables (espacios, fechas, números, códigos, duplicados)
│   ├── parameters.py          # Último valor usado de los parámetros de cada etapa (parametros.json)
│   └── errors.py              # Registro de errores técnicos en errores.log
├── stages/
│   ├── __init__.py            # Registro de etapas disponibles (STAGES)
│   └── stage_NN_<name>/       # __init__.py, config.py, process.py, ESPECIFICACION.md
├── output/                    # Archivos generados por la CLI (no se versiona)
└── tests/
    ├── helpers.py             # make_xlsx(): crea archivos de prueba en memoria
    ├── stage_99_fake/         # Etapa ficticia para probar el núcleo
    ├── test_cleaning.py / test_audit.py / test_reader.py / test_runner.py
    ├── test_stages.py         # Comparación contra casos históricos
    └── cases/                 # Datos reales (NO se versionan en git)
        └── stage_NN/<week>/
            ├── inputs/<id_entrada>/*.xlsx   # Una carpeta por entrada de la etapa
            └── expected.xlsx
```

### 4.2 Entradas de una etapa

Cada etapa declara en su `config.py` las entradas que necesita. Una etapa puede tener:

- Una sola entrada con un solo archivo.
- Una entrada que acepta **varios archivos con la misma estructura** (por ejemplo, un archivo por área). El lector los une en un solo `DataFrame`.
- **Varias entradas con estructuras distintas** (por ejemplo, un reporte de compromisos y un reporte de pagos).

Cada entrada define: identificador, etiqueta para el usuario, si acepta varios archivos, si es obligatoria, hoja, fila de encabezados y columnas esperadas con su tipo. Opcionales:

- `sheet: None`: usa la primera hoja sin validar su nombre (útil cuando el sistema que exporta cambia el nombre).
- `allow_extra_columns` (por defecto `False`: columnas no declaradas detienen el proceso). Con `True`, las columnas no declaradas se leen y pueden tener encabezados repetidos (se conserva la primera); un encabezado declarado repetido sigue siendo error (EST-005).
- `check_column_order` (por defecto `False`): exige que las columnas estén en el orden declarado en `columns` (EST-008).
- `per_date: {"input": <entrada>, "column": <columna>}`: entrada por fecha, con **un archivo por cada fecha distinta** de esa columna de otra entrada (declarada antes en `INPUTS`). Las fechas se toman sin la hora y las celdas vacías se ignoran. `core.runner.input_dates` valida la entrada de origen y devuelve las fechas, para que la interfaz muestre un cargador por fecha; el ejecutor recibe esos archivos como `{fecha: archivo}` y verifica (EST-007) que no falte ni sobre ninguna fecha. Cada registro leído lleva en la columna interna `_input_date` la fecha de su archivo, para que la etapa la compare con los datos.
- `columns: None`: estructura todavía sin especificar; solo se verifica que el archivo abra como `.xlsx`.
- `ignore_unnamed_columns` (por defecto `False`): las columnas sin encabezado se ignoran aunque tengan datos (cálculos auxiliares al final de la hoja, como en el B2 de la Etapa 5); sin esta opción detienen el proceso (EST-006).
- `workbook` (por defecto `False`, solo con `columns: None`): la entrada llega a `process` como `{nombre esperado o nombre del archivo: WorkbookFile}` con el libro de openpyxl abierto con los valores (`data_only`), para etapas que copian pestañas (Etapa 5). `core.reader.load_values_workbook` descarta en memoria las tablas dinámicas, que hacían la lectura de minutos. Al cargar (`validate_input`) solo se verifica que abra.
- `header_row: "auto"` (`HEADER_AUTO`): para archivos cuyos encabezados cambian de fila. El lector toma como encabezados la primera de las primeras 30 filas (`HEADER_SEARCH_ROWS` de `core/reader.py`) que tenga **todas** las columnas declaradas; si ninguna las tiene, EST-003. La fila encontrada queda en `ReadResult.header_row` y en el log de carga («encabezados en la fila 8»). Necesita `columns`.
- `fast_read` (por defecto `False`): lee el archivo con python-calamine, unas diez veces más rápido, pero solo los valores, sin la apariencia de la hoja (`ReadResult.style` queda en `None`). Para archivos de apoyo muy grandes que no dan forma al archivo de salida (el AP Voucher). Diferencias con openpyxl: los números llegan como decimales (`7.0`) y las fechas sin hora como fecha.
- `expected_files` (solo con `multiple: True`): `{nombre: expresión regular}`, los archivos que deben llegar en la entrada, cada uno reconocido por su nombre (sin extensión, sin distinguir mayúsculas). `core.runner.expected_file_matches` arma la tabla de control (archivo esperado, archivo cargado, estado) que la interfaz muestra debajo del cargador desde el principio; un archivo que no se reconoce, que coincide con varios o que está repetido deshabilita Procesar, y el ejecutor se detiene (EST-007) si falta alguno. `expected_files_title` es el título de la primera columna de la tabla (por ejemplo «Periodo»). Permite cargar varios archivos distintos en un solo campo sin perder el control de cuál es cuál.
- `name_contains` (por ejemplo `"E01_procesado"`): texto que debe aparecer en cualquier parte del nombre del archivo (sin distinguir mayúsculas). Si no lo contiene, `core.runner.file_name_warnings` genera una advertencia que la interfaz muestra al cargar el archivo y el ejecutor deja en el log de ejecución. No detiene el proceso.

Al leer, el lector agrega a cada registro dos columnas internas:

- `_source_file`: nombre del archivo del que proviene.
- `_source_row`: número de fila real en ese archivo de Excel.

Las filas anteriores a los encabezados (títulos del reporte) no forman parte de los datos: el lector las guarda en `ReadResult.title_rows` y el ejecutor las registra como eliminadas (hoja *Acciones*) con la regla común `LIM-003`, antes de llamar a `process`. No cuentan como registros eliminados (`RunSummary.title_rows_removed` las cuenta aparte).

Estas columnas permiten que el log siempre apunte al archivo y la fila que el usuario puede buscar. Se eliminan del archivo de salida. Las etapas deben conservarlas en el `DataFrame` que devuelven para que funcione el resaltado de hallazgos.

El lector también guarda la apariencia de la hoja (`ReadResult.style`: nombre, estilos de encabezado y de datos por columna, anchos) para repetirla en el archivo de salida (sección 8.2).

**Valores leídos:** el lector usa openpyxl y entrega cada celda tal como está guardada en Excel (texto, número o fecha nativa), sin inferencia de tipos de pandas (`DataFrame` con `dtype=object`). No se convierte todo a texto porque eso volvería ambiguos los números y fechas nativos (`1.234` o `05/03/2024`). La conversión explícita la hace `convert_columns` según el tipo declarado. Los encabezados se comparan después de limpiar espacios; las filas vacías al final de la hoja se ignoran.

### 4.3 Contrato de una etapa

Cada etapa expone en su `__init__.py`:

```python
NAME = "Etapa 1 - Consolidación de reportes de áreas"   # Texto visible para el usuario
DESCRIPTION = "Une los reportes de las áreas, limpia y valida los datos."
INPUTS = config.INPUTS
RULES = config.RULES      # Opcional: reglas propias {código: descripción}
APPLIED_RULES = config.APPLIED_RULES   # Opcional: códigos de todas las reglas que aplica, en orden
INPUT_ANALYSIS = {"treasury_reports": analyze_payments}   # Opcional: análisis de un archivo por fecha al cargarlo
RULE_FILLS = {"VAL-301": "F8CBAD"}   # Opcional: color de resaltado por regla en lugar del de la severidad
RESULT_NOTICE = result_notice         # Opcional: notificación con los resultados, al terminar
OUTPUT_LAYOUT = config.OUTPUT_LAYOUT  # Opcional: formato propio del archivo de salida
PARAMETERS = config.PARAMETERS        # Opcional: valores que el usuario escribe al procesar

def process(inputs: dict[str, pd.DataFrame], audit: AuditLog) -> pd.DataFrame:
    """Recibe los datos de cada entrada, ya leídos y validados, y devuelve
    los datos procesados. Todo cambio, hallazgo o eliminación se reporta en `audit`."""
```

- `inputs` tiene una llave por cada entrada declarada. Si la entrada acepta varios archivos, su `DataFrame` ya contiene todos los archivos unidos. Una entrada opcional no cargada llega como `DataFrame` vacío con sus columnas.
- La etapa **no lee ni escribe archivos** y **no interactúa con la interfaz**. Todo se reporta a través de `audit`.
- `process` se organiza como una secuencia de funciones pequeñas, una por regla, en el orden del flujo (sección 5). Antes de cada una se llama `audit.step("<qué se está haciendo>")` para que el paso aparezca en el log de ejecución. `tests/stage_99_fake/process.py` muestra el patrón.
- `INPUT_ANALYSIS` (opcional) asocia una entrada por fecha con la función de la etapa que analiza sus registros: `analyze(data, source, day, audit) -> (summary, ok)`, donde `source` son los datos de la entrada de origen (por ejemplo, el ETY), `summary` la información calculada para el usuario y `ok` si no hay diferencias (si es `False`, la primera línea de `summary` describe la diferencia y la interfaz la resalta; las líneas que empiezan con dos espacios se muestran dentro de la anterior). `core.runner.load_date_sources` lee y valida el archivo de origen y devuelve sus fechas y datos; `core.runner.analyze_date_file` lee y valida el archivo de una fecha apenas se carga y le aplica esa función, sin generar archivos; devuelve `DateFileAnalysis(audit, summary, ok)`. Las reglas deben ser las mismas que aplica `process` (llamar a una función común), para que Procesar dé el mismo resultado.
- `PARAMETERS` (opcional): valores que el usuario escribe al procesar porque cambian con el tiempo y no deben obligar a cambiar el código (el PAC vigente de la Etapa 4): `{clave: {"label", "default", "help", "remember"}}`; con `"remember": False` el valor no se guarda ni se propone (el usuario lo escribe en cada procesamiento y «Nuevo procesamiento» vacía el campo). Si la etapa los declara, `process` recibe un tercer argumento, `parameters` (`{clave: valor}`, sin espacios sobrantes). `run_stage(..., parameters=...)` los revisa en el paso «Revisando los parámetros de la etapa», los deja en el log y se detiene si uno está vacío o no existe; el que no se recibe toma su `default`. Las interfaces proponen el último valor usado, que `core/parameters.py` guarda en `parametros.json` (`PARAMETERS_FILE`, no se versiona) después de cada procesamiento exitoso; si el archivo falta o está dañado, se usa el `default`. El ejecutor no lee ese archivo.
- `process` puede devolver, en lugar de un `DataFrame`, `{nombre de archivo: Workbook}` cuando la etapa genera varios archivos: el ejecutor los entrega en un ZIP (`core.writer.workbooks_zip`, salida `<nombre>_E<NN>_procesado.zip`) y la interfaz ofrece «Descargar archivos procesados (ZIP)».
- `OUTPUT_LAYOUT` (opcional) define la estructura y el formato del archivo de salida cuando deben ser los de otro archivo (por ejemplo, el Detalle de pago) y no los del archivo cargado: `sheet_name`, `header_height`, `header` (fuente, tamaño, negrita, color y relleno), `data` (fuente y tamaño) y `columns` en orden, cada una con `width` y, opcionales, `format`, `align` y `header_fill`. `core.writer.layout_style` lo convierte en `SheetStyle`; encabezados y datos llevan bordes finos y la fuente, alineación y formato de número se aplican también a la columna completa (sirve aunque la salida no tenga datos). Con `OUTPUT_LAYOUT` no se aplican los formatos de moneda de `INPUTS` y el formato de número de cada columna prevalece sobre los formatos por defecto (fecha `dd/mm/yyyy`, números). `process` devuelve las columnas en ese orden.
- El código de etapa de los archivos generados (`E01`) y el nombre que se usa cuando hay varios archivos de entrada (`area_reports`) salen del nombre de la carpeta; por eso debe seguir el formato `stage_NN_<name>`.

### 4.4 Registro de etapas

`stages/__init__.py` contiene la lista `STAGES` con las etapas disponibles en el orden del proceso. Agregar una etapa = crear su carpeta, importarla y añadirla a esta lista (importación explícita, sin carga dinámica). El número de etapa en la CLI es la posición en esta lista.

### 4.5 Clase `AuditLog`

Clase en `core/audit.py`. Recibe el catálogo de reglas (comunes + `RULES` de la etapa) y rechaza códigos no declarados o severidades inválidas.

- `change(source_file, source_row, column, old_value, new_value, rule)`
- `finding(source_file, source_row, column, severity, rule, description, value, suggested_action)`
- `removal(source_file, source_row, rule, reason, row_data)`

En bloque, para no escribir ciclos celda por celda en las etapas:

- `change_column(df, column, new_values, rule, changed=None)`: registra solo las celdas que cambian.
- `finding_column(df, mask, column, severity, rule, description, suggested_action)`
- `remove_rows(df, mask, rule, reason)`: registra y devuelve el `DataFrame` sin esas filas (`reason` puede ser texto o una `Series` por fila).
- `column_added(column, rule, rows)`: registra una columna calculada nueva una sola vez (aparece en *Acciones* como «Columna agregada»), no celda por celda.
- `transformation(rule, detail)`: registra una transformación de toda la tabla, como un ordenamiento (aparece en *Acciones* como «Transformación»).

Log de ejecución (lo que el usuario ve en vivo en la interfaz y en la CLI, y la hoja *Ejecución* del log):

- `step(title)`: empieza un paso y cierra el anterior. Al cerrarse, si el paso no tuvo notas, su resultado se calcula solo con lo registrado durante el paso (filas eliminadas, celdas modificadas, hallazgos por severidad, columnas agregadas, transformaciones) o «Sin cambios».
- `note(text, ok=True)`: resultado escrito a mano (✓ o ✗); lo usa el ejecutor para la verificación y la validación de estructura. Si un paso usa notas, el resumen automático no se agrega: para conservarlo y añadir detalle, llamar primero `audit.note(audit.step_summary())`.
- `finish_step()`, `steps`, `step_lines()` y `steps_df()`. El ejecutor crea el `AuditLog` con `on_line=progress`, que recibe cada línea apenas se produce. `StageError.steps` tiene el log hasta el error.

Tabla de acciones: `actions` guarda todos los registros (cambios, hallazgos, eliminaciones, columnas agregadas y transformaciones) en el orden en que ocurrieron, con el paso en curso. `actions_df()` los muestra en una sola tabla (Paso, Fila, Acción, Columna, Detalle, Qué hacer, Regla, seguidas de todas las columnas del registro); leída de arriba abajo, permite reconstruir todo lo que se hizo. La columna Archivo solo aparece cuando se procesan varios archivos (`multiple_files`). El registro de un cambio o hallazgo es el original del archivo (el ejecutor lo guarda con `remember_source_rows`); el de una eliminación, el que se guardó al eliminarla. Es la tabla que ve el usuario en la interfaz y la hoja *Acciones* del log.

Funciones comunes relacionadas en `core/cleaning.py`: `flag_repeated_values` (hallazgo por cada registro con un valor repetido, sin eliminar) y `sort_rows` (orden estable por una columna, vacíos al final). El resaltado de hallazgos funciona aunque se reordenen o eliminen filas, porque se ubica por `_source_file` y `_source_row`.

**Fórmulas de Excel en la salida:** una columna puede contener `core.writer.ExcelFormula(template, number_format)`. En la plantilla, las columnas se nombran entre llaves (`"={VR. BRUTO}-{Importe}"`) y el escritor las convierte en la celda de la misma fila de salida (`=E2-J2`), así que la fórmula sigue siendo correcta si cambian las posiciones o se eliminan filas. openpyxl no calcula fórmulas: el valor aparece al abrir el archivo en Excel, y las pruebas históricas no comparan esas celdas.

## 5. Flujo estándar de una etapa

El ejecutor siempre sigue este orden:

1. **Verificación de entradas:** están todas las entradas obligatorias y no hay archivos de más en las entradas de un solo archivo.
2. **Lectura:** cada archivo se lee en la hoja configurada. Se agregan `_source_file` y `_source_row`. Los archivos de una misma entrada se unen.
3. **Validación de estructura (estricta), archivo por archivo:** hoja, encabezados, columnas obligatorias, columnas sobrantes y, si se configura, orden de columnas. Si cualquier archivo falla, **se detiene sin generar resultados** y se explican todos los problemas de todos los archivos.
4. **Procesamiento de la etapa** (`process`), que internamente sigue este orden:
   1. Limpieza (espacios, caracteres invisibles, filas vacías, filas de totales).
   2. Conversión de tipos (fechas, números, códigos).
   3. Consolidación (unión o cruce de entradas), si aplica.
   4. Eliminación de duplicados.
   5. Validaciones de negocio (generan hallazgos).
   6. Transformaciones (cálculos, columnas nuevas, reestructuración).
5. **Construcción de resultados:** archivo de salida y archivo de log, en memoria. Se quitan las columnas internas del archivo de salida.
6. **Entrega:** la interfaz muestra el resumen y ofrece la descarga (no guarda copia); la CLI guarda los archivos en `output/`.

## 6. Configuración

- Por ahora vive en el código, en `config.py` de cada etapa y en `core/settings.py`.
- Los `config.py` contienen **solo datos** (constantes, listas, diccionarios). Nada de lógica.
- Constantes en MAYÚSCULAS, con un comentario en español que explique cada una.
- Cualquier valor que pueda cambiar (nombres de columnas, catálogos, umbrales, llaves de duplicados) va en configuración, nunca escrito directamente en `process.py`.
- Los nombres de columnas se escriben exactamente como aparecen en los archivos de Excel (en español), aunque el código esté en inglés.
- Diseñar pensando en que más adelante la configuración pueda leerse desde un archivo externo, sin cambiar la lógica.

Ejemplo:

```python
# stages/stage_01_area_reports/config.py

# Entradas que necesita la etapa.
INPUTS = {
    "area_reports": {
        "label": "Reportes de las áreas",   # Texto que ve el usuario
        "multiple": True,                   # Acepta varios archivos con la misma estructura
        "required": True,
        "sheet": "Ejecucion",
        "header_row": 1,                    # 1 = primera fila de la hoja
        # Columnas obligatorias y su tipo: "text", "code", "number", "currency", "date"
        "columns": {
            "Codigo Proyecto": "code",
            "Fecha Registro": "date",
            "Valor Comprometido": "number",
            "Fuente": "text",
        },
    },
}

# Columnas que, juntas, identifican un registro duplicado
DUPLICATE_KEY = ["Codigo Proyecto", "Fecha Registro", "Valor Comprometido"]

# Valores permitidos por columna
VALID_VALUES = {
    "Fuente": ["PGN", "Cooperación", "Otros"],
}

# Reglas propias de la etapa: código y descripción en español
RULES = {
    "VAL-001": "La fuente debe ser uno de los valores permitidos",
}
```

## 7. Reglas y códigos

Cada regla tiene un código único que aparece en el log, para poder rastrear qué la produjo.

- Formato: `<TIPO>-<NNN>`, por ejemplo `LIM-001`.
- Tipos: `EST` estructura, `LIM` limpieza, `TIP` conversión de tipos, `CON` consolidación, `DUP` duplicados, `VAL` validación de negocio, `TRA` transformación.
- Las reglas comunes están en `core/rules.py` (`EST-001…008` aparecen en los mensajes de error de estructura; `LIM-001…003`, `TIP-001…005` y `DUP-001` quedan en el log). Las específicas de cada etapa, en el `RULES` de su `config.py`, sin repetir códigos comunes. `APPLIED_RULES` (opcional) lista, en el orden en que se aplican, todas las reglas de la etapa, comunes incluidas; `core.stage.applied_rules` arma con ella la tabla que el usuario consulta en la interfaz («Reglas que aplica esta etapa») y en la hoja *Reglas* del log. Sin `APPLIED_RULES` se usa el orden de `RULES`. Las descripciones se escriben para el usuario, en lenguaje sencillo. Convención: la etapa NN usa la serie NNx (etapa 1: `LIM-101`, `VAL-101`, …); las comunes usan 00x.
- Para comparar textos de negocio (por ejemplo, un valor que identifica filas a eliminar) usar `comparable_text`, que ignora mayúsculas, tildes y espacios sobrantes.

## 8. Archivos generados

### 8.1 Entrega y nombres

- En Streamlit, el usuario descarga ambos archivos con botones de descarga.
- La interfaz **no guarda copia**: los archivos quedan solo donde el navegador guarda las descargas. Si se pierden, se generan de nuevo procesando los mismos archivos (el proceso es repetible y no cambia los originales). No hay auditoría que exija conservar cada procesamiento.
- La CLI guarda los resultados en la carpeta `output/` de la aplicación, su única forma de entrega. Nunca sobrescribe un archivo existente (`save_result` agrega `_1`, `_2`, …).
- Nombres:
  - Salida: `<nombre del archivo original>_E<NN>_procesado.xlsx` (por ejemplo `ETY_septiembre_E01_procesado.xlsx`).
  - Log: `<nombre del archivo original>_E<NN>_log.xlsx`.
  - El nombre original sigue un estándar de nombrado y **no se modifica** (ni se recorta). Si el archivo de entrada ya trae la marca `_E<NN>_procesado` de una etapa anterior, en cualquier parte del nombre, se cambia en su lugar por la de esta etapa (`ETY_E01_procesado_v2` → `ETY_E02_procesado_v2`), para que el nombre no crezca de etapa en etapa; el número de copia que la sigue (`_1`, ` (1)`) se quita.
  - El nombre sale de la **primera entrada** de la etapa (las demás son de apoyo, como los informes de Tesorería de la Etapa 2). Si esa entrada tiene varios archivos no hay un único nombre original: se usa el nombre de la etapa (`<nombre_etapa>_E<NN>_procesado.xlsx`).

### 8.2 Archivo de salida

- Contiene los datos procesados con la estructura que espera la etapa siguiente.
- **Conserva la apariencia del archivo original** (el primero cargado), para que el usuario se fije solo en los datos: nombre de la hoja, estilo de los encabezados (fuente, relleno, bordes), fuente y formato de número de cada columna y anchos de columna. El lector la guarda en `ReadResult.style` (`core.writer.capture_style`) y el ejecutor se la pasa a `build_output`. Una columna nueva (por ejemplo, una calculada) toma el estilo de la columna a su izquierda y se ajusta su ancho.
- Además: filtros activos, panel inmovilizado en el encabezado y fechas como fecha (`dd/mm/aaaa`). Los formatos que exige una regla (moneda, fórmulas, fechas) prevalecen sobre el formato original. Sin estilo original (archivos sin formato), los encabezados van en negrita y la hoja se llama «Datos».
- Las celdas con hallazgos se resaltan con color según severidad (Error: rojo, Advertencia: amarillo claro), o con el color de su regla si la etapa lo declara en `RULE_FILLS` (`{código: color RGB}`). Si una celda tiene varios hallazgos, gana el de mayor severidad y, con la misma, el último.

### 8.3 Archivo de log (Excel)

Solo tres hojas, para que el usuario revise lo mismo que vio en pantalla:

| Hoja           | Columnas                                                                                                                                                                                                                                                             |
| -------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **Ejecución**  | Paso, Resultado: el log de ejecución, en el orden en que ocurrió (el mismo que se ve en pantalla)                                                                                                                                                                       |
| **Acciones**   | Paso, archivo (solo con varios archivos), fila, acción (Fila eliminada, Valor modificado, Hallazgo (severidad), Columna agregada, Transformación), columna, detalle, qué hacer, regla y todas las columnas del registro. En el orden en que ocurrió cada acción. Es exactamente la tabla «Acciones realizadas» de la interfaz               |
| **Reglas**     | Orden, código y descripción de cada regla que aplica la etapa (la misma lista que se consulta en la interfaz)                                                                                                                                                     |

- **Fila origen** = número de fila en el archivo de entrada (el que el usuario ve en Excel).
- Severidades: `Error` (requiere corrección manual antes de la siguiente etapa), `Advertencia` (revisar), `Información`.
- Todas las hojas con filtros activos y paneles inmovilizados en el encabezado.

### 8.4 Errores técnicos

- El usuario nunca ve un _traceback_ de Python. Ve un mensaje claro en español (`core/errors.py`).
- El detalle técnico se guarda en `errores.log`, en la carpeta de la aplicación, con fecha y hora.

## 9. Interfaces

### 9.1 Streamlit (`app.py`)

Flujo:

1. **Barra lateral:** nombre y versión de la herramienta, y selección de la etapa con botones de opción (todas a la vista, en el orden del proceso; no una lista desplegable).
2. **Área principal:** nombre y descripción de la etapa, y una sección plegable «Reglas que aplica esta etapa» con las reglas en orden, como lista numerada de texto (sin tabla).
3. **Un cargador de archivos por cada entrada declarada**, con su etiqueta. Solo acepta `.xlsx` y permite varios archivos cuando la entrada lo indica. En una entrada por fecha (`per_date`), al cargar el archivo de origen se valida su estructura (los errores se muestran de inmediato) y aparece un cargador por fecha; Cada archivo de una fecha se valida y analiza apenas se carga (`analyze_date_file`): debajo de su cargador aparece la información calculada, en verde (`st.success`) o en rojo (`st.error`) si la etapa encontró diferencias, o el error (`st.error`). Lo que se hace al cargar (validación del archivo de origen, con `load_date_sources(..., audit)`, y análisis de cada archivo) se muestra debajo de los campos de carga en las pestañas «Log de ejecución» y «Acciones realizadas», que se reemplazan por los resultados al procesar. Los archivos por fecha se guardan en `st.session_state.saved_reports` (por etapa, entrada y fecha) y no en el cargador, porque Streamlit borra el contenido de un cargador que deja de mostrarse: al volver a cargar el archivo de origen, las fechas que siguen en él conservan su archivo y se vuelven a analizar. Un archivo guardado se muestra con su nombre y un botón «Quitar» (para reemplazarlo); «Nuevo procesamiento» los borra. Procesar se habilita cuando todas las fechas obligatorias tienen archivo y ninguno tiene errores. En una etapa con entradas por fecha, la fila de botones (Procesar, descargas, «Nuevo procesamiento») y sus mensajes van justo debajo del cargador de la primera entrada (el ETY), no al final. Las demás entradas (las que no son por fecha ni su origen) también se validan apenas se cargan, solo en su estructura (`core.runner.validate_input`, guardado en `st.session_state.validation_cache`): si tienen errores, aparecen debajo de su cargador y deshabilitan Procesar (si pasan, no se muestra nada), y la lectura y validación quedan en el log de carga. Las reglas de la etapa se aplican solo al procesar. Si el nombre de un archivo no contiene el texto esperado (`name_contains`), aparece una advertencia (`st.warning`) debajo de su cargador, sin bloquear Procesar.
4. **Parámetros de la etapa** (`PARAMETERS`): un campo de texto por cada uno, debajo de los cargadores, con el último valor usado. Si queda vacío, Procesar se deshabilita, sin mensaje de error (para no saturar la pantalla). Cambiar un parámetro después de procesar quita los resultados, como cambiar un archivo.
5. **Botón "Procesar"**, deshabilitado hasta que estén cargadas todas las entradas obligatorias (y sin errores de estructura). Cuando hay resultados, a su lado aparecen los botones de descarga y "Nuevo procesamiento". Los mensajes de éxito o error van justo debajo de esta fila.
6. **Log de ejecución en vivo:** cada paso y su resultado aparecen a medida que avanzan, en la pestaña «Log de ejecución» de la sección de abajo (`log_section`, la misma del log de carga y de los resultados), no en un bloque aparte. Si el proceso se detiene, el log queda en pantalla y muestra en qué paso falló.
7. **Resultados:** pestañas «Log de ejecución» y «Acciones realizadas» (una sola tabla, en orden cronológico), sin copia en `output/`. Si la etapa declara `RESULT_NOTICE(audit) -> list[str]` (en `StageResult.notice`), debajo del mensaje de éxito aparece una notificación de información (`st.info`) con esas líneas (las que empiezan con dos espacios van dentro de la anterior); la CLI las imprime. No se muestran métricas. Si después de procesar cambia algún archivo cargado (`st.session_state.result_files`), los resultados dejan de mostrarse y hay que procesar de nuevo.
8. **Botón "Nuevo procesamiento"** (junto a Procesar) para limpiar la pantalla.

Reglas:

- Todos los textos de la interfaz en español y en lenguaje no técnico.
- Los resultados se guardan en `st.session_state` para que descargar un archivo no vuelva a ejecutar el procesamiento.
- Los errores se muestran con `st.error` y un mensaje claro de qué hacer.
- `app.py` debe ser delgado: no contiene reglas de negocio.
- Se puede probar sin navegador con `streamlit.testing.v1.AppTest` (no admite carga de archivos; para los resultados, precargar `session_state`).

### 9.2 Configuración de Streamlit (`.streamlit/config.toml`)

Desactiva estadísticas de uso, limita el servidor a `localhost`, fija `maxUploadSize = 200` MB y define el azul como color principal (botón Procesar) en `[theme.light]` y `[theme.dark]`. No poner nada en `[theme]`, ni colores ni `base`: Streamlit lo toma como un tema único y quita el selector de tema del menú. **Tema inicial:** la interfaz abre en oscuro (`DEFAULT_THEME` en `core/settings.py`) y el usuario puede cambiarlo en el menú. Streamlit no ofrece esto por configuración: un script en `app.py`, al final de la barra lateral, guarda el tema en `localStorage` (`stActiveTheme-<ruta>-v2`, la llave interna donde Streamlit guarda la elección del usuario) la primera vez que se abre en cada navegador, con la marca `fcp_default_theme_applied` para no volver a imponerlo. Al actualizar Streamlit, verificar que la llave siga igual; si cambia, solo se pierde el tema inicial. **Sin traducción automática:** el mismo script marca la página con `translate="no"` y `<meta name="google" content="notranslate">`, porque el traductor de Chrome o Edge cambia los textos («VR. BRUTO» → «realidad virtual») y hace fallar a Streamlit (`NotFoundError: removeChild`). Los botones de descarga se pintan de verde con un bloque de CSS en `app.py` (colores en `core/settings.py`); "Nuevo procesamiento" queda neutro. La aplicación **solo se ejecuta localmente**. No se publica en Streamlit Community Cloud ni en ningún servidor.

### 9.3 Inicio para el usuario final

- `start_windows.bat` y `start_mac.command` ejecutan `uv run streamlit run app.py` desde la carpeta de la herramienta, lo que abre la herramienta en el navegador.
- El usuario solo necesita instalar uv una vez (documentado en el `README.md`).
- `start_mac.command` debe tener permisos de ejecución.

### 9.4 Línea de comandos (`cli.py`)

Solo modo no interactivo: `--stage N` y `--input <id_entrada> <archivos...>` (repetible). En una entrada por fecha cada archivo va con su fecha: `--input treasury_reports 2026-09-22=ruta.xlsx`. Los parámetros de la etapa van con `--param <clave> <valor>` (repetible); sin él se usa el último valor usado. Guarda los resultados en `output/`, imprime el log de ejecución en vivo y las rutas de los archivos generados y termina con código 0 (éxito), 1 (error de procesamiento) o 2 (argumentos inválidos).

## 10. Manejo de datos

- Convertir explícitamente con `core/cleaning.py`. No confiar en la conversión automática de pandas.
- **Textos:** quitar espacios al inicio y final, espacios dobles, espacios no separables (`\xa0`), saltos de línea y caracteres invisibles. No quitar tildes ni cambiar mayúsculas salvo que la regla lo indique. Una celda con solo espacios queda vacía.
- **Códigos:** siempre texto. Conservar ceros a la izquierda; se quita el `.0` de códigos guardados como número.
- **Números:** soportar formato colombiano (`1.234.567,89`), formato estadounidense, símbolo `$` y negativos con signo o entre paréntesis. Con un solo separador se asume uso colombiano (`1,5` = 1.5; `45.000` = 45000); `1,234` genera además una Advertencia por ambigüedad. Si un valor no se puede convertir, se registra un hallazgo Error y la celda conserva el valor original (resaltada); nunca se reemplaza silenciosamente por cero o vacío.
- **Moneda:** el tipo `currency` se convierte igual que un número (regla `TIP-005`) y en el archivo de salida se escribe con formato de moneda (`CURRENCY_FORMAT_EXCEL`). El ejecutor toma el formato del tipo declarado en `INPUTS`.
- **Fechas:** soportar fechas nativas de Excel, número serial de Excel, texto `dd/mm/aaaa` y `aaaa-mm-dd`. Asumir día/mes (nunca mes/día). Si es ambiguo (año de dos dígitos) o inválido, se registra un hallazgo.
- **Cambios por conversión:** solo se registran cuando el valor visible cambia (`"1.234,5"` → 1234.5), no cuando solo cambia el tipo (`"1234"` → 1234).
- **Vacíos:** distinguir vacío de cero (`core.audit.is_empty`).
- **Filas a eliminar:** filas completamente vacías y filas de totales o subtotales (según reglas de cada etapa), siempre registradas en el log (hoja *Acciones*).
- **Varios archivos:** los duplicados se buscan tanto dentro de cada archivo como entre archivos (`remove_duplicates`). El motivo indica el archivo y la fila del registro original.
- **Confidencialidad:** sin envío de datos a internet, sin telemetría. Los datos reales no se suben a git.

## 11. Estilo de código

- **Código en inglés:** nombres de variables, funciones, clases, módulos, carpetas y constantes.
- **En español:** comentarios, _docstrings_, mensajes al usuario (interfaz, errores, log) y documentación (`README.md`, `ESPECIFICACION.md`, `CHANGELOG.md`).
- Los nombres de columnas de Excel se mantienen tal como vienen en los archivos (español).
- Funciones pequeñas que hagan una sola cosa, con un _docstring_ corto que explique qué hace y por qué.
- Clases solo cuando simplifiquen (`AuditLog`, `dataclasses` para estructuras de datos). Sin herencia ni patrones complejos.
- Usar _type hints_ sencillos.
- Seguir PEP 8.
- Comentarios que expliquen el **porqué**, no el qué.
- Sin "magia": nada de metaprogramación, decoradores propios ni carga dinámica innecesaria.

## 12. Pruebas

- **Unitarias** (`test_cleaning.py`, `test_audit.py`, `test_reader.py`, `test_runner.py`): datos pequeños inventados creados con `tests/helpers.make_xlsx`, incluyendo casos raros (vacíos, formatos mixtos, textos con caracteres invisibles). El flujo completo se prueba con `tests/stage_99_fake`.
- **Históricas** (`test_stages.py`): para cada etapa de `STAGES` y cada caso en `tests/cases/stage_NN/<week>/`, se procesan los archivos de `inputs/<id_entrada>/` y se compara contra `expected.xlsx`. El reporte de diferencias indica fila, columna, valor obtenido y valor esperado. Sin casos, la prueba aparece como omitida.
- Las pruebas llaman directamente al ejecutor, sin pasar por Streamlit.
- Una diferencia no es automáticamente un error de la herramienta: puede ser un error del proceso manual. Se analiza y documenta.
- Ninguna etapa se considera lista sin pasar los casos históricos disponibles.

## 13. Versionamiento y documentación

- `.gitignore` excluye `tests/cases/`, `output/`, todos los `.xlsx`, `.venv/`, `__pycache__/`, `errores.log` y `parametros.json`.
- La versión se cambia **solo** en `pyproject.toml` (`MAYOR.MENOR.PARCHE`); `core/settings.py` la lee de ahí. Aparece en la interfaz.
- `CHANGELOG.md` actualizado en cada versión.
- `README.md` con instrucciones de instalación y uso para Windows y macOS, paso a paso, para alguien sin experiencia técnica.
- Cada etapa tiene su `ESPECIFICACION.md`: archivos de entrada esperados, reglas aplicadas (con código), archivo de salida y tareas manuales que siguen siendo responsabilidad del usuario.

## 14. Cómo agregar una etapa

1. Escribir `ESPECIFICACION.md` con el usuario de negocio **antes** de programar.
2. Crear la carpeta `stages/stage_NN_<name>/` con `__init__.py` (contrato 4.3), `config.py` (incluyendo `INPUTS` y `RULES`) y `process.py`. Tomar `tests/stage_99_fake/` como modelo.
3. Registrar la etapa en `stages/__init__.py`.
4. Reunir al menos un caso histórico en `tests/cases/stage_NN/`.
5. Ejecutar pruebas y revisar diferencias.
6. Verificar la etapa en Streamlit.
7. Actualizar `CHANGELOG.md` y la versión.

## 15. Fuera de alcance en v1

- Ejecutable empaquetado (PyInstaller u otro).
- Publicación en servidores o en la nube.
- Encadenamiento automático de etapas.
- Integración con Power BI o bases de datos.
- Configuración en archivos externos.
- Formatos distintos de `.xlsx`.

## 16. Instrucciones para Claude Code

- El mantenedor tiene conocimientos básicos de Python: al proponer o hacer cambios, explicar en lenguaje sencillo qué se hizo y por qué.
- **No inventar reglas de negocio.** Si una regla no está en la `ESPECIFICACION.md` de la etapa, preguntar.
- Usar siempre uv para gestionar dependencias y ejecutar comandos.
- Consultar antes de agregar dependencias o cambiar la arquitectura.
- Respetar el contrato de etapa (sección 4.3) y el flujo estándar (sección 5).
- Toda transformación nueva debe reportarse en `AuditLog`. Si no aparece en el log, la implementación está incompleta.
- Agregar o actualizar pruebas con cada cambio.

## 17. Supuestos por confirmar

- Cada etapa genera **un solo archivo** de salida.
- Cada archivo de entrada tiene **una hoja** a procesar.
- Los archivos de entrada son `.xlsx`.
