# Etapa 5 – Ejecución de los PPO

Objetivo: generar los archivos con la información de la ejecución de los PPO.

**Estado actual:** se cargan en un campo los 5 archivos de la ejecución global (reconocidos por su nombre) y se escribe el nombre de quien elabora («Elaboró»). La etapa genera los 25 archivos de las subcuentas, uno por subcuenta, y los entrega juntos en un ZIP. Cada pestaña de periodo es la copia de la pestaña de la subcuenta en el global del periodo (el global es la fuente de verdad); las pestañas que todavía no tienen fuente (detalle de compromisos, detalle de pagos, pestañas propias de una subcuenta) se crean vacías, solo con sus encabezados. Los archivos de las subcuentas del mes anterior no se cargan: las pestañas, sus nombres y los encabezados de las pestañas vacías están en `config.py` (`SUBACCOUNTS` y `EMPTY_SHEETS`). El análisis que sustenta estas reglas está en [ANALISIS_GENERACION_SUBCUENTAS.md](ANALISIS_GENERACION_SUBCUENTAS.md).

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

Todos los archivos deben tener la misma fecha de corte en el nombre (por ejemplo OCTUBRE-31-26); si falta en alguno o no coinciden, la etapa se detiene sin generar resultados. Las pestañas se buscan por nombre (sin distinguir mayúsculas ni espacios sobrantes). Al abrirlos se descartan en memoria las tablas dinámicas, que solo hacían lenta la lectura (con el ejemplo de octubre, el procesamiento completo tarda unos 20 segundos).

### Parámetro «Elaboró»

Nombre de quien elabora los archivos. Obligatorio; se propone el último valor usado (en la CLI, `--param prepared_by "Nombre"`).

## Reglas aplicadas

| Código | Regla |
| --- | --- |
| EST-001 | Cada archivo debe abrir como `.xlsx` |
| EST-007 | Deben estar los 5 archivos globales, uno por periodo |
| TRA-501 | Cada pestaña de periodo de una subcuenta es la copia de la pestaña de la subcuenta en el archivo global del periodo: solo valores (sin fórmulas), con su formato (fuentes, rellenos, bordes, celdas combinadas, anchos y altos) |
| LIM-501 | Las sumas sueltas a la derecha de la tabla no se copian. La tabla termina en la última columna con encabezado de texto encima de la primera fila «TOTAL» (columnas A a C) |
| LIM-503 | Debajo de la última fila «TOTAL RECURSOS APROPIACIÓN» (en 2018, «TOTAL RECURSOS ASIGNADOS») el global trae una validación: el total del detalle de apropiación menos los recursos asignados (por ejemplo `=D95-AL28`). No se copia. Si no da 0 (valor absoluto de 1 o más), el log la marca con ✗ y el aviso final la lista, porque el detalle no cuadra con los recursos asignados. Si debajo de esa fila hay algún texto, se copia todo |
| LIM-502 | Los valores negativos de centavos (entre -1 y 0) se escriben como 0 |
| TRA-502 | La fecha del rótulo «Fecha de reporte» es la fecha de corte de los archivos globales (se conserva el rótulo y el separador) |
| TRA-503 | En «Elaboró:» va el nombre que escribe el usuario |
| TRA-506 | Todas las columnas de las pestañas copiadas quedan visibles, aunque estén ocultas en el archivo global (una columna con ancho 0 toma un ancho visible). Las filas ocultas se conservan como en el global |
| TRA-504 | Las pestañas sin fuente se crean vacías, solo con sus encabezados (`EMPTY_SHEETS`). Si un archivo global no tiene la pestaña de una subcuenta (por ejemplo, PRIMERA INFANCIA en 2020), la pestaña se crea vacía y el log lo indica con ✗, para conseguir su fuente |
| TRA-505 | Cada subcuenta queda en su archivo «POA-PPO <subcuenta> <dd-mm-aa>.xlsx» o «PPO <subcuenta> <dd-mm-aa>.xlsx» (fecha de corte); todos se entregan juntos en un ZIP |

Las columnas mostradas (TRA-506) se cuentan por pestaña en el log. Cada valor ajustado (LIM-502, TRA-502, TRA-503) queda en *Acciones* con el archivo global, la fila y la celda (`pestaña!columna`).

## Archivo de salida

Un ZIP (`ppo_execution_E05_procesado.zip`) con un archivo por subcuenta de `SUBACCOUNTS`, con sus pestañas en el orden declarado. Agregar una subcuenta o una pestaña = agregarla en `config.py`. Al terminar, una notificación lista las pestañas creadas vacías.

## Tareas manuales del usuario

- Revisar en el global el detalle de apropiación de las pestañas cuya validación no da 0 (LIM-503; el aviso final las lista).
- Completar las pestañas creadas vacías (detalle de compromisos, detalle de pagos y pestañas propias de algunas subcuentas) mientras se define su fuente.
- Conseguir la fuente de las pestañas que faltan en los globales (el log las marca con ✗).
- Revisar en el log los valores ajustados.
