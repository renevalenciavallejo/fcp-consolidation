# Etapa 5 – Ejecución de los PPO

Objetivo: generar los archivos con la información de la ejecución de los PPO.

**Estado actual:** se cargan en un campo los 5 archivos de la ejecución global (reconocidos por su nombre), el archivo B2 de presupuesto revisado y se escribe el nombre de quien elabora («Elaboró»). La etapa genera los 25 archivos de las subcuentas, uno por subcuenta, y los entrega juntos en un ZIP. Cada pestaña de periodo es la copia de la pestaña de la subcuenta en el global del periodo (el global es la fuente de verdad); las pestañas que todavía no tienen fuente (detalle de pagos, pestañas propias de una subcuenta) se crean vacías, solo con sus encabezados. El detalle de compromisos sale de la pestaña BASE del B2. Solo se generan las subcuentas activas, las del ejemplo de octubre (`SUBACCOUNTS`). Los archivos de las subcuentas del mes anterior no se cargan: las pestañas, sus nombres y los encabezados de las pestañas vacías están en `config.py` (`SUBACCOUNTS` y `EMPTY_SHEETS`). El análisis que sustenta estas reglas está en [ANALISIS_GENERACION_SUBCUENTAS.md](ANALISIS_GENERACION_SUBCUENTAS.md).

## Archivos de entrada

### Ejecución global de los PPO

Cinco archivos con la información global de la ejecución, uno por año y uno por periodo, cargados en el mismo campo (todos a la vez o uno por uno). Todos son obligatorios.

| Periodo | Ejemplo de nombre |
| --- | --- |
| 2018 | Ejecución POA 2018 - NOVIEMBRE-30-26.xlsx |
| 2019 | Ejecución POA 2019 - NOVIEMBRE-30-26.xlsx |
| 2020 | Ejecución POA 2020 - NOVIEMBRE-30-26.xlsx |
| 2021 | Ejecución PPO 2021 - NOVIEMBRE-30-26.xlsx |
| 2022-2030 | Ejecución PPO 2022 - 2030 - NOVIEMBRE-30-26.xlsx |

| Elemento | Valor esperado |
| --- | --- |
| Cantidad | Exactamente un archivo por periodo |
| Hojas | Una pestaña por subcuenta, con formatos distintos entre pestañas |
| Lectura | Rápida (solo valores), porque son libros grandes con muchas pestañas |
| Reconocimiento del periodo | Por el nombre del archivo: «POA» o «PPO» seguido del periodo, sin distinguir mayúsculas (en 2022-2030 se aceptan espacios alrededor del guion). No se lee del contenido, porque las pestañas tienen formatos distintos. Así la fecha de corte del final del nombre (NOVIEMBRE-30-26) no se confunde con el periodo |

Debajo del campo, una tabla de control muestra, por periodo, el archivo cargado y su estado. Si un archivo no se reconoce, coincide con más de un periodo o hay dos archivos del mismo periodo, Procesar se deshabilita hasta corregirlo; si falta un periodo, no se puede procesar (EST-007).

Todos los archivos deben tener la misma fecha de corte en el nombre (por ejemplo OCTUBRE-31-26); si falta en alguno o no coinciden, la etapa se detiene sin generar resultados. Las pestañas se buscan por nombre (sin distinguir mayúsculas ni espacios sobrantes). Al abrirlos se descartan en memoria las tablas dinámicas, que solo hacían lenta la lectura (con el ejemplo de octubre y el B2, el procesamiento completo tarda cerca de un minuto).

### B2 presupuesto revisado

Archivo B2 de presupuesto revisado (por ejemplo «B2_PPT0_REVISADA Oct-31-26.xlsx»), obligatorio. Es la fuente del detalle de compromisos: según el área del proceso, el detalle sale de la pestaña BASE filtrada por subcuenta (columna X, SUBCUENTA), ocultando las columnas que no se necesitan.

| Elemento | Valor esperado |
| --- | --- |
| Hoja | `BASE`, encabezados en la fila 1 |
| Columnas obligatorias | Las 28 que pasan al detalle (ITEM, ID SOLICITUD, TERCERO, …, TOTAL COMPROMETIDO, TOTAL PAGADO, PENDIENTE POR PAGAR) y SUBCUENTA (`INPUTS` de `config.py`) |
| Otras columnas | Se aceptan (unas 150: pagos por mes, validaciones); las que no tienen encabezado (cálculos auxiliares al final, columnas ER a EW) se ignoran |
| Lectura | Rápida (solo valores), unos 4 segundos para 23.000 filas |

Se valida apenas se carga; si le falta una columna o la hoja BASE, no se puede procesar. Las subcuentas de BASE sin archivo (no activas, por ejemplo JUSTICIA ESPECIAL PARA LA PAZ) y las filas sin SUBCUENTA (sumas sueltas al final) no se usan; el log las cuenta.

### Parámetro «Elaboró»

Nombre de quien elabora los archivos. Obligatorio; se propone el último valor usado (en la CLI, `--param prepared_by "Nombre"`).

## Reglas aplicadas

| Código | Regla |
| --- | --- |
| EST-001 | Cada archivo debe abrir como `.xlsx` |
| EST-007 | Deben estar los 5 archivos globales, uno por periodo |
| TRA-501 | Cada pestaña de periodo de una subcuenta es la copia de la pestaña de la subcuenta en el archivo global del periodo: solo valores (sin fórmulas), con su formato (fuentes, rellenos, bordes, celdas combinadas, anchos y altos) y la paleta de colores (tema) del global, para que los tonos no cambien. Quedan inmovilizadas las mismas filas y columnas del global (casi siempre 6 filas y 2 columnas) y la pestaña abre desde el principio, sin importar hasta dónde se había desplazado el global al guardarlo |
| LIM-501 | Las sumas sueltas a la derecha de la tabla no se copian. La tabla termina en la última columna con encabezado de texto encima de la primera fila «TOTAL» (columnas A a C) |
| LIM-503 | Debajo de la última fila «TOTAL RECURSOS APROPIACIÓN» (en 2018, «TOTAL RECURSOS ASIGNADOS») el global trae una validación: el total del detalle de apropiación menos los recursos asignados (por ejemplo `=D95-AL28`). No se copia. Si no da 0 (valor absoluto de 1 o más), el log la marca con ✗ y el aviso final la lista, porque el detalle no cuadra con los recursos asignados. Si debajo de esa fila hay algún texto, se copia todo |
| LIM-502 | Los valores negativos de centavos (entre -1 y 0) se escriben como 0 |
| LIM-504 | Las celdas de `BLANK_CELLS` (`config.py`, por subcuenta y pestaña) se dejan en blanco: rótulos que el global arrastra de cortes anteriores y no cumplen ninguna función. Hoy, solo R3 de POA 2020 en TEJIENDO PAZ - FUNCIONAMIENTO (la segunda «FECHA DE REPORTE : 31/05/2023» de la pestaña FUNCIONAMIENTO del global 2020). Se aplica antes de TRA-502, así que esa celda no se actualiza. Los demás rótulos de fecha repetidos de los globales (O8 de REINCORPORACIÓN y PRIMERA INFANCIA y S7 de SUSTITUCION en 2019; AG2 de SUSTITUCION en 2018) se siguen actualizando con TRA-502 |
| TRA-502 | La fecha del rótulo «Fecha de reporte» es la fecha de corte de los archivos globales (se conserva el rótulo y el separador) |
| TRA-503 | En «Elaboró:» va el nombre que escribe el usuario |
| TRA-506 | Todas las columnas de las pestañas copiadas quedan visibles, aunque estén ocultas en el archivo global (una columna con ancho 0 toma un ancho visible). Las filas ocultas se conservan como en el global |
| TRA-507 | El detalle de compromisos («Detalle POA - PPO» o «Detalle PPO») son los registros de BASE cuya SUBCUENTA es la de la subcuenta (`base_subaccount` de `SUBACCOUNTS`; sin distinguir mayúsculas, tildes ni espacios), en el orden de BASE, solo con las columnas del detalle de cada subcuenta (`EMPTY_SHEETS`; la columna de BASE de cada una en `DETAIL_SOURCE_COLUMNS`). «POA-PPO» sale de «POA-PPO (2)» y «TOTAL COMPROMETIDO - TOTAL CON CDP» de «TOTAL COMPROMETIDO», como en los detalles de octubre. Solo valores, con el formato de los detalles de octubre (`DETAIL_LAYOUT`): encabezados azul oscuro con letra blanca en negrilla (rojos los de CDP y CRP de 2018, verdes los de 2019), Calibri Light 10, bordes finos, texto ajustado, textos largos a la izquierda, fechas en `dd/mm/aaaa`, valores en formato contable con «$», anchos por columna, encabezado inmovilizado y con filtros. Si BASE no tiene registros de la subcuenta, el detalle se crea vacío (TRA-504) |
| TRA-508 | Al final del detalle va la fila TOTAL con la suma de TOTAL COMPROMETIDO, TOTAL PAGADO y PENDIENTE POR PAGAR, como valores, con el formato de los encabezados. La validación que los archivos de octubre tenían debajo (pagado del detalle menos pagado de la pestaña de periodo) no se agrega |
| TRA-504 | Las pestañas sin fuente se crean vacías, solo con sus encabezados (`EMPTY_SHEETS`). Si un archivo global no tiene la pestaña de una subcuenta (por ejemplo, PRIMERA INFANCIA en 2020), la pestaña se crea vacía y el log lo indica con ✗, para conseguir su fuente |
| TRA-505 | Cada subcuenta queda en su archivo «POA-PPO <subcuenta> <dd-mm-aa>.xlsx» o «PPO <subcuenta> <dd-mm-aa>.xlsx» (fecha de corte); todos se entregan juntos en un ZIP |

Las columnas mostradas (TRA-506) se cuentan por pestaña en el log. Cada valor ajustado (LIM-502, LIM-504, TRA-502, TRA-503) queda en *Acciones* con el archivo global, la fila y la celda (`pestaña!columna`).

## Archivo de salida

Un ZIP (`ppo_execution_E05_procesado.zip`) con un archivo por subcuenta de `SUBACCOUNTS`, con sus pestañas en el orden declarado. Agregar una subcuenta o una pestaña = agregarla en `config.py`. Al terminar, una notificación lista las pestañas creadas vacías.

## Tareas manuales del usuario

- Revisar en el global el detalle de apropiación de las pestañas cuya validación no da 0 (LIM-503; el aviso final las lista).
- Completar las pestañas creadas vacías (detalle de pagos y pestañas propias de algunas subcuentas) mientras se define su fuente.
- Agregar en `SUBACCOUNTS` una subcuenta que se active (con su `base_subaccount`), o quitar una que deje de estar activa.
- Conseguir la fuente de las pestañas que faltan en los globales (el log las marca con ✗).
- Revisar en el log los valores ajustados.
