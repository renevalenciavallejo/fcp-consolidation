# Historial de cambios

Formato: `MAYOR.MENOR.PARCHE`. La versión se define en `pyproject.toml`.

## 1.7.1 – 2026-12-15

- Etapa 4: los registros con DESPLAZAMIENTO en CONCEPTO conservan su número de contrato en CONTRATO, en lugar de cambiarlo por GV. Con él vuelven a tener VIGENCIA y CONTRATO_2, y a buscarse en la Ejecución presupuestal. Solo quedan en GV los que no traen número de contrato (la fórmula da #¡VALOR!; regla TRA-413). Se retira la regla TRA-416.

## 1.7.0 – 2026-12-14

- Etapa 4: nuevo campo opcional «Entradas contables». Los encabezados se buscan (en el ejemplo están en la fila 6) y solo se exigen las columnas Ref y Descripción Cuenta Alternativa. Si se carga, los registros cuyo comprobante aparece en Ref en una entrada con «MULTAS Y MORA» se marcan con ese texto en la columna nueva MULTAS_ENTRADAS_CONTABLES, a la derecha, y el log de ejecución los lista (regla VAL-402).

## 1.6.0 – 2026-12-14

- Etapa 5 (Ejecución de los PPO): genera los 25 archivos de las subcuentas a partir de los 5 archivos de la ejecución global y los entrega juntos en un ZIP. Cada pestaña de periodo es la copia (valores y formato, con la misma paleta de colores y las mismas filas y columnas inmovilizadas) de la pestaña de la subcuenta en el global, sin las sumas sueltas a la derecha de la tabla, con los centavos negativos en 0, la fecha de reporte igual a la fecha de corte y el nombre escrito en el nuevo campo «Elaboró». Todas las columnas quedan visibles, aunque estén ocultas en el archivo global. La validación de debajo del detalle de apropiación (total del detalle menos recursos asignados) no se copia; si no da 0, el log y el aviso final la muestran. Nuevo campo obligatorio «B2 presupuesto revisado»: el detalle de compromisos de cada subcuenta («Detalle POA - PPO» o «Detalle PPO») son los registros de la subcuenta en la pestaña BASE del B2, con las columnas y el formato de los detalles de las subcuentas (encabezados azules, rojos los de 2018 y verdes los de 2019, valores con «$») y una fila TOTAL al final. Las pestañas sin fuente se crean vacías con sus encabezados. Los archivos se nombran «POA-PPO <subcuenta> <dd-mm-aa>» o «PPO <subcuenta> <dd-mm-aa>».
- Núcleo: una entrada puede ignorar las columnas sin encabezado aunque tengan datos (`ignore_unnamed_columns`). Una entrada puede leerse como libro completo (`workbook`), para etapas que copian pestañas; al abrirlo se descartan las tablas dinámicas, que hacían la lectura muy lenta. Una etapa puede generar varios archivos, que se descargan en un ZIP.
- Nuevo script `compare_files.py`: compara los valores de dos archivos de Excel, sin los estilos, e indica la hoja y la celda de cada diferencia. Funciona solo, copiado en cualquier carpeta (`uv run compare_files.py original.xlsx nuevo.xlsx`).
- Etapa 5: en el archivo de TEJIENDO PAZ - FUNCIONAMIENTO, la celda R3 de la pestaña POA 2020 queda en blanco. El global trae ahí una segunda «FECHA DE REPORTE» de un corte anterior, que no cumple ninguna función y antes se actualizaba con la fecha de corte (regla LIM-504). Las celdas que se dejan en blanco se declaran en `BLANK_CELLS` de `config.py`.

## 1.5.0 – 2026-12-02

- Etapa 3: los encabezados del AP Voucher ya no tienen que estar en la fila 20. La herramienta los busca en las primeras 30 filas y toma la primera que tiene Comprobante, Estado Cierre y Acción (el reporte los trae en la fila 1, 8 o 20, según cómo se exporte). Las filas anteriores se tratan como título, y el log de carga indica en qué fila se encontraron.
- Núcleo: una entrada puede declarar `header_row: "auto"` para que se busque su fila de encabezados.

- Etapa 4: si CONCEPTO contiene DESPLAZAMIENTO, CONTRATO es siempre GV, aunque CONCEPTO traiga un número de contrato (regla TRA-416). Antes solo se asignaba GV cuando la fórmula de CONTRATO daba #¡VALOR!. En esos registros VIGENCIA queda vacía y no se buscan fuentes en la Ejecución presupuestal. El cambio de cada registro queda en Acciones.

## 1.4.1 – 2026-11-27

- Etapa 4: en la validación con la Ejecución presupuestal (regla VAL-401), la fuente CLAUSULAS DE APREMIO se incluye en FUENTES_EJECUCION_PRESUPUESTAL sin importar el valor de PENDIENTE POR PAGAR (aunque sea 0).

## 1.4.0 – 2026-11-27

- Etapa 4: nuevo campo opcional «Ejecución presupuestal». Si se carga, se valida apenas se carga que tenga la estructura del archivo de referencia (las 33 columnas en orden, encabezados en la fila 1); si no la tiene, no se puede procesar. Al procesar, por cada registro con CONTRATO numérico y VIGENCIA se buscan en ella los registros del mismo CONTRATO y AÑO CONTRATO con PENDIENTE POR PAGAR mayor que 0, y los nombres distintos de sus fuentes de recursos (FUENTE DE RECURSOS FIN_FOR_004), separados por coma, se escriben en la columna nueva FUENTES_EJECUCION_PRESUPUESTAL, a la derecha, aunque se encuentre un solo registro (por ejemplo, «PGN, FONDO PAZ (CONVENIO 736-2022)»; regla VAL-401). Si no se encuentra ninguno, la celda queda vacía. El log lista los contratos con más de una fuente. Sin el archivo, la columna no se agrega.

## 1.3.0 – 2026-11-20

- Etapa 1: los registros de reprogramación, cuyo Más Info contiene «REPR» (por ejemplo, REPR o Reprogramación, sin distinguir mayúsculas ni tildes), se señalan como Advertencia: la celda de Más Info queda en amarillo, como el Comprobante repetido, con la acción «Revisar el registro de reprogramación» (regla VAL-103). No se cambia ni se elimina nada.

## 1.2.0 – 2026-11-20

- Etapa 4: nuevo campo «Número de la semana (INFORME_SEMANAL)», debajo del PAC vigente. Su valor se escribe en la columna INFORME_SEMANAL de todos los registros (regla TRA-415). Se escribe como texto, con sus ceros (1010 o 0010). Es obligatorio en cada procesamiento y, a diferencia del PAC vigente, no se recuerda (en la CLI, `--param weekly_report 1010`).
- Interfaz: un parámetro vacío deshabilita Procesar sin mostrar un mensaje en rojo, para no saturar la pantalla.
- Núcleo: un parámetro puede declararse con `remember: False` (no se guarda en `parametros.json`).
- Interfaz: la página le indica al navegador que no la traduzca. El traductor automático de Chrome o Edge cambiaba los textos (por ejemplo, «VR. BRUTO» por «realidad virtual») y hacía aparecer el error «NotFoundError: removeChild» al cargar los informes de pago en la Etapa 2.

## 1.1.0 – 2026-11-20

- Interfaz: ya no aparece el botón Deploy ni las opciones de desarrollador de Streamlit (Rerun, Clear cache). El menú conserva el cambio entre tema claro y oscuro.
- Etapa 4: el PAC vigente (valor de RECURSOS para los Subfideicomisos del PAC y los Programas 0001 y 0002) ya no está fijo en el código: se escribe en el campo «PAC vigente» de la interfaz (o con `--param current_pac` en la CLI). La herramienta propone el último valor usado, que guarda en `parametros.json`, y lo deja en el log de ejecución. Si el campo queda vacío, no se puede procesar.
- Núcleo: las etapas pueden declarar parámetros (`PARAMETERS`), valores que el usuario escribe al procesar porque cambian con el tiempo.
- Etapa 4: PERIODO_DE_COBRO se calcula a partir de los meses que menciona CONCEPTO, por nombre completo o abreviatura, y se escribe como texto (no como fórmula): «Febrero de 2026» o, si abarca varios meses, «Febrero a Marzo de 2026» (regla TRA-414). El año es el que sigue al último mes; si CONCEPTO no lo trae, el de FECHA_DE_PAGO. Si no menciona ningún mes, la celda queda vacía y el log lo indica.
- Etapa 4: cuando la fórmula de CONTRATO da #¡VALOR!, CONTRATO toma el valor del término que contenga CONCEPTO (por ejemplo, DESPLAZAMIENTO → GV, RENTA_BASICA → RB, CAJA MENOR → CM, ADR_PROY_PROD_PIDAR → PIDAR; regla TRA-413), sin distinguir mayúsculas ni tildes. Si contiene varios, gana el más largo. Si no contiene ninguno, se deja la fórmula para ajustarlo manualmente y el log lo indica.
- Etapa 4: excepción por PROGRAMA en RECURSOS y FUENTE_DE_RECURSOS (reglas TRA-408 y TRA-406). Con Programa 0001 o 0002: PAC JULIO 2026 y PGN; con 0005: RENDIMIENTOS y OTROS; con 0016: CLAUSULA DE APREMIO y OTROS. Con cualquier otro Programa, o sin Programa, se sigue aplicando la relación por Subfideicomiso. El PAC vigente se cambia en un solo lugar (`CURRENT_PAC`).
- Etapa 4: TIPO_DE_PAGO y NO_BENEFICIARIOS salen de CONCEPTO: si contiene BENEF_<número>_ (por ejemplo BENEF_14_), MASIVO y ese número; si no la contiene, o es BENEF_1_, INDIVIDUAL y 1 (regla TRA-412).
- Etapa 4: RANGO lleva en todos los registros el año en que se genera el archivo (regla TRA-411).
- Etapa 4: CONTRATO_2 se escribe en cada fila con la fórmula del Detalle de pago, que une CONTRATO y VIGENCIA con un guion (`=+CONCATENATE(O2,"-",P2)`, regla TRA-410).
- Etapa 4: VIGENCIA se asigna cuando el CONTRATO es un número: se toma de la expresión CONTRATO_<número>-<vigencia> de CONCEPTO (CONTRATO_1345-2025 → 2025; regla TRA-409). Si el CONTRATO está vacío o no es un número, o CONCEPTO no tiene la expresión, queda en blanco.
- Etapa 4: RECURSOS se asigna según el SUBFIDEICOMISO (regla TRA-408), con la relación de 44 Subfideicomisos (por ejemplo, PAC JULIO 2026, FONDO PAZ o el convenio). Si el Subfideicomiso no está en la relación o está vacío, la celda queda vacía y el log lo indica.
- Etapa 4: NOMBRE_SUBFIDEICOMISO_PAGO se asigna según el SUBFIDEICOMISO (regla TRA-407), con la relación de 44 Subfideicomisos, sin espacios al final. Si el Subfideicomiso no está en la relación o está vacío, la celda queda vacía y el log lo indica.
- Etapa 4: FUENTE_DE_RECURSOS se asigna según el SUBFIDEICOMISO (PGN u OTROS, regla TRA-406), con la relación de 44 Subfideicomisos. Si el Subfideicomiso no está en la relación o está vacío, la celda queda vacía y el log lo indica.

## 1.0.0 – 2026-11-12

Primera versión para uso de los usuarios: Etapas 1 a 4 (limpieza del reporte ETY, conciliación de pagos, cruce con el AP Voucher e integración al Detalle de pago).

- Etapa 4: se copian también Cuenta → CUENTA (como número) y Programa → PROGRAMA (como texto, con sus ceros). Todos los registros llevan los valores fijos del Detalle de pago: FIDUCIARIA_QUE_EFECTUO_EL_PAGO «FIDUPREVISORA», GL 656, Q_PAGOS «1», AMORTIZACION_ANTICIPO 0 y MULTA 0 (regla TRA-405).
- Etapa 4: se copian también Más Info → CONCEPTO y Subfideicomiso → SUBFIDEICOMISO (como número, igual que IDENTIFICACION). CONTRATO se escribe en cada fila con la fórmula del Detalle de pago, que toma de CONCEPTO el número de contrato (regla TRA-404).
- Etapa 4: se copian también Asiento → ASIENTO, Comprobante → COMPROBANTE (con el prefijo «656-») y Nº Sec Doc → NO_SEC_DOC. VALIDACION (la Diferencia del ETY) se escribe en cada fila con la misma fórmula de Diferencia (`=E2-F2-G2-H2-I2-J2`, regla TRA-403), porque el resultado de esa fórmula no queda guardado en el archivo del ETY y no se puede copiar.
- Etapa 4: IDENTIFICACION se escribe como número en el Detalle de pago, para que Excel no la marque como «Número almacenado como texto». Los valores con otros caracteres o ceros a la izquierda se dejan como texto y se cuentan en el log.
- Etapa 4: al procesar, se copian fila por fila y sin cambios los valores del reporte ETY a las columnas del Detalle de pago (Identificación → IDENTIFICACION, Tercero Principal → TERCERO, FECHA DE PAGO → FECHA_DE_PAGO, VR. BRUTO a VR. TASAS → VR_BRUTO a VR_TASAS e Importe → VR_NETO; regla TRA-402). Las fechas y valores toman el formato de la columna destino del Detalle de pago; las demás columnas quedan vacías. Con `OUTPUT_LAYOUT`, el formato de número de cada columna prevalece sobre los formatos por defecto de la herramienta.
- Etapa 4 – Integración al Detalle de pago: carga y validación de la estructura del reporte ETY procesado en la Etapa 3 (25 columnas en orden, encabezados en la fila 1; advertencia si el nombre no contiene `E03_procesado`). Procesar genera, por ahora sin datos, un archivo con la estructura y el formato del Detalle de pago (34 columnas, encabezados azules y verdes, anchos y formatos de celda; regla TRA-401). Nueva opción de etapa `OUTPUT_LAYOUT`: formato propio del archivo de salida, en lugar del formato del archivo cargado.
- Las celdas con hallazgos Error se resaltan con un rojo más fuerte, en todas las etapas, para que se distingan mejor.
- Etapa 1: al final se valida que cada Cuenta pertenezca a su Subfideicomiso, según el Excel «RELACIÓN SUBCUENTAS Y CUENTAS BANCARIAS» (regla VAL-102). Si no están relacionados o falta alguno de los dos, la celda de Cuenta queda en rojo, aunque esté vacía, y el hallazgo Error queda en Acciones. No detiene el procesamiento ni cambia valores.
- La interfaz abre en tema oscuro la primera vez en cada navegador. El usuario puede cambiarlo en el menú de la aplicación (⋮) y su elección se conserva.
- La eliminación de los registros sin Programa cuyo Más Info contiene «REN-RENDIMIENTOS», «Pago de ReteICA», «rendimientos bancarios», «RETEICA», «Retefuente» o «Estampillas» pasa de la Etapa 1 (LIM-103) a la Etapa 2 (LIM-202), y se aplica al procesar, después de conciliar: los informes de pago de Tesorería ahora traen esos pagos y, si se eliminaban antes, los totales no coincidían. La Etapa 1 conserva esos registros sin marcarlos.
- La interfaz ya no guarda una copia de cada resultado en la carpeta `output/`: los archivos se descargan con los botones. La línea de comandos sigue guardándolos en `output/`.
- Etapa 3: el AP Voucher se lee con python-calamine (nueva dependencia y opción de entrada `fast_read`). Con el archivo real (21.000 registros), la validación al cargarlo pasa de unos 17 s a 1,6 s. Las demás entradas se siguen leyendo con openpyxl.
- Procesar es mucho más rápido con archivos grandes: el registro completo de cada acción (hoja Acciones) se arma solo cuando se necesita, en lugar de prepararlo de antemano para todos los registros leídos. Con el AP Voucher real, Procesar en la Etapa 3 pasa de unos 38 s a 1,8 s.
- Mientras se valida la estructura de un archivo cargado aparece un mensaje de espera debajo de su campo, para que la pantalla no parezca congelada con archivos grandes como el AP Voucher.
- Etapas 1 y 3: el reporte ETY se valida en su estructura apenas se carga, como en la Etapa 2. Si tiene errores, aparecen debajo de su campo y deshabilitan Procesar; lo que se hizo queda en las pestañas «Log de ejecución» y «Acciones realizadas».
- Etapa 3: el AP Voucher se valida en su estructura apenas se carga (si tiene errores, aparecen debajo de su campo y deshabilitan Procesar). Los comprobantes cerrados y cancelados se buscan solo al procesar y, al terminar, una notificación de información los lista e indica el color de cada caso. Nueva opción de etapa `RESULT_NOTICE`.
- Etapa 3: se lee el AP Voucher (encabezados en la fila 20; las filas 1 a 19 de título quedan en Acciones; columnas obligatorias Comprobante, Estado Cierre y Acción, las demás se aceptan). Se señalan como Advertencia los registros del reporte ETY cuyo comprobante está en el AP Voucher con Estado Cierre «Cerrado» (regla VAL-301, resaltado en naranja claro) o con Acción «Cancelado» (regla VAL-302, resaltado en gris claro). El log de ejecución lista los comprobantes encontrados y Acciones indica las filas del AP Voucher. No detiene el procesamiento; el reporte ETY sale sin cambios.
- Nueva opción de etapa `RULE_FILLS`: color de resaltado propio para los hallazgos de una regla, en lugar del color de su severidad.
- Etapa 3 – Cruce con el AP Voucher: carga y validación de la estructura del reporte ETY procesado en la Etapa 2 (25 columnas en orden, encabezados en la fila 1; advertencia si el nombre no contiene `E02_procesado`) y carga del archivo AP Voucher (por ahora solo se verifica que abra como .xlsx). Las validaciones contra el AP Voucher se agregarán a medida que se especifiquen.
- Etapa 2: la advertencia del nombre del reporte ETY aparece solo si el nombre no contiene `E01_procesado` (antes, si no terminaba en `_E01_procesado`). La opción de entrada `name_suffix` pasa a ser `name_contains`.
- El archivo descargado conserva el nombre del archivo cargado y cambia la marca de la etapa anterior por la de la etapa actual en el mismo lugar (`ETY_E01_procesado_v2` → `ETY_E02_procesado_v2`); antes, si la marca no estaba al final, se agregaba otra.
- Etapa 2: el botón Procesar y, al terminar, los de descarga y «Nuevo procesamiento» quedan justo debajo del campo del reporte ETY.
- El log en vivo del procesamiento se muestra en la pestaña «Log de ejecución» de la sección de abajo, en lugar de un bloque aparte.
- Si después de procesar se cambia algún archivo cargado (por ejemplo, se corrige el reporte ETY), los resultados dejan de mostrarse y hay que procesar de nuevo.
- Etapa 1: después de eliminar duplicados y antes de señalar los comprobantes repetidos, se eliminan los registros sin Programa cuyo Más Info contiene «REN-RENDIMIENTOS», «Pago de ReteICA» o «rendimientos bancarios» (regla LIM-103). Cada uno queda en la hoja Acciones del log.
- Etapa 2: se identifican los comprobantes del reporte ETY que no están en el informe de pago de su fecha (regla VAL-203). Al cargar el informe, la notificación se pone roja y lista cada comprobante con su VR. BRUTO (hasta 20); al procesar, cada uno queda como Error en su registro del ETY (resaltado en la salida y en Acciones). No detiene el procesamiento.
- Etapa 2: los informes de pago se conservan por fecha. Si se corrige el reporte ETY y se vuelve a cargar (o se carga otro), las fechas que ya tenían informe lo reutilizan y se vuelven a validar contra el nuevo ETY, sin cargarlos de nuevo; las fechas nuevas piden archivo. Cada informe se muestra con un botón «Quitar» para reemplazarlo. «Nuevo procesamiento» los borra.
- Etapa 2: el total de Impt Bruto de cada informe de pago se compara con el total de VR. BRUTO del reporte ETY de la misma FECHA DE PAGO (regla VAL-202). Al cargar el informe, la sección debajo de su campo queda verde si son iguales y roja si no (con la diferencia resaltada y solo los dos totales); al procesar, la diferencia queda en el log. No detiene el procesamiento.
- Etapa 2: cada informe de pago se valida y analiza apenas se carga (estructura, UN AP656, F Ejec, comprobantes repetidos y total de Impt Bruto). Debajo de su campo aparece la información calculada (registros AP656, descartados y total de Impt Bruto) o, si no pasa la validación, el error; en ese caso Procesar queda deshabilitado. Debajo de los campos de carga, las pestañas «Log de ejecución» y «Acciones realizadas» muestran todo lo que se hizo con los archivos al cargarlos (validación del ETY y análisis de cada informe); al procesar, se reemplazan por el log completo. Nueva opción de etapa `INPUT_ANALYSIS`.
- Etapa 2: en memoria, se deja un solo registro por Comprobante en cada informe de pago (regla DUP-201; los descartados quedan en Acciones) y se informa el total de Impt Bruto de cada informe y de todos (regla TRA-201). Comprobante e Impt Bruto pasan a ser columnas obligatorias de la hoja Pagos.
- Corrección: una etapa con entrada por fecha ya no falla cuando la columna de origen no tiene fechas.
- Etapa 2: si el nombre del reporte ETY no termina en `_E01_procesado`, se muestra una advertencia al cargarlo («¿Está seguro de que es el reporte ETY procesado en la Etapa 1?») y queda en el log de ejecución. No detiene el procesamiento. Nueva opción de entrada `name_suffix`.
- Etapa 2: de cada informe de pago de Tesorería se lee la hoja Pagos (columnas obligatorias F Ejec y UN; las demás se aceptan), se toman solo los registros con UN AP656 (regla LIM-201) y se verifica que su F Ejec sea la fecha del campo donde se cargó el informe; si no coincide, se detiene sin generar resultados e indica el informe, las fechas y las filas (regla VAL-201).
- Con `allow_extra_columns`, las columnas no declaradas pueden tener encabezados repetidos (se conserva la primera).
- Los registros de una entrada por fecha llevan la columna interna `_input_date` con la fecha de su archivo.
- Etapa 2: al cargar el reporte ETY se valida su estructura y aparece un campo para cargar el informe de pago de Tesorería de cada fecha distinta de FECHA DE PAGO (las vacías se ignoran). Todos son obligatorios; por ahora solo se verifica que abran como .xlsx.
- Entradas por fecha (`per_date` en `INPUTS`): un archivo por cada fecha distinta de una columna de otra entrada. `columns: None` indica una estructura todavía sin especificar. En la línea de comandos, cada archivo va con su fecha: `aaaa-mm-dd=ruta`.
- El nombre de los archivos generados sale de la primera entrada de la etapa cuando esta tiene un solo archivo, aunque se carguen otros archivos de apoyo.

- La etapa se elige en la barra lateral con botones de opción, todas a la vista, en lugar de una lista desplegable.
- Etapa 2 – Conciliación de pagos: carga y validación de la estructura del archivo procesado en la Etapa 1 (25 columnas en orden, encabezados en la fila 1). Las reglas de conciliación se agregarán a medida que se especifiquen.
- El nombre de los archivos generados ya no crece cuando el archivo de entrada trae el número de copia (`_E01_procesado_1` o `_E01_procesado (1)`).
- El log queda con tres hojas: Ejecución, Acciones (la misma tabla «Acciones realizadas» de la interfaz) y Reglas. Se quitan Resumen, Hallazgos, Cambios y Eliminados, cuyo contenido ya está en Acciones.
- El usuario puede consultar las reglas que aplica la etapa, en orden y con su código: en la interfaz (sección plegable «Reglas que aplica esta etapa») y en la nueva hoja «Reglas» del log. Cada etapa declara el orden en `APPLIED_RULES`.
- Las reglas de estructura (EST) se describen como lo que se valida.
- Etapa 1: la descripción y la etiqueta de carga ya no incluyen «(Todos Pagos X Comprobante)»; la descripción enumera las reglas aplicadas.
- Etapa 1, paso 7: Producto (X) se suma a Dpto y Cd Fnd como diferencia aceptada en el caso 2.2.
- Etapa 1: antes de buscar duplicados se eliminan los registros con Diferencia 0 de un Comprobante cuando VR. BRUTO es 0 (o está vacío) en todos ellos (regla LIM-102).
- El archivo procesado conserva la apariencia del archivo original: nombre de la hoja (antes siempre «Datos»), estilo de los encabezados, fuente y formato de cada columna y anchos. Las columnas nuevas toman el estilo de la columna a su izquierda; los formatos de moneda, fórmulas y fechas que exigen las reglas se mantienen.
- Etapa 1 – Limpieza del reporte ETY: validación de la estructura del reporte de pagos (primera hoja, encabezados en la fila 4, 24 columnas en orden).
- Opciones de entrada `sheet: None` (primera hoja, sin validar el nombre) y `check_column_order` (regla EST-008).
- Si los encabezados de un archivo están en otra fila, el mensaje de error indica en cuál.
- Tipo de columna `currency` (moneda, regla TIP-005): se convierte como número y se escribe con formato de moneda.
- Etapa 1: las columnas E a J (VR. BRUTO a Importe) se convierten a moneda.
- Etapa 1: se eliminan las filas con Descripción «Distribución Caja» (regla LIM-101), registradas en Eliminados.
- Función `comparable_text` para comparar textos sin tener en cuenta mayúsculas, tildes ni espacios sobrantes.
- Etapa 1: columna Diferencia a la derecha de Importe con la fórmula `=E-F-G-H-I-J` de Excel (regla TRA-101).
- Soporte de fórmulas de Excel en el archivo de salida (`ExcelFormula`), con referencias por nombre de columna.
- Registro de columnas calculadas en el log (`AuditLog.column_added`, sección «Columnas agregadas» del Resumen).
- Etapa 1: los registros con Comprobante repetido se señalan como Advertencia (VAL-101) y la tabla se ordena por Comprobante (TRA-102).
- Funciones `flag_repeated_values` y `sort_rows`, y registro de transformaciones de tabla en el log (`AuditLog.transformation`).
- Las filas de título anteriores a los encabezados (filas 1 a 3 del reporte ETY) quedan registradas en la hoja Eliminados (regla LIM-003) y se informan aparte en el resumen.
- La interfaz muestra un log de ejecución en vivo (cada paso y su resultado: archivos verificados, estructura validada, filas de título eliminadas, reglas de la etapa) en lugar de las métricas de resultados. Si el proceso se detiene, el log indica en qué paso.
- Nueva hoja «Ejecución» en el log de Excel con los mismos pasos. La CLI imprime el mismo log en lugar del resumen de conteos.
- Las pestañas Hallazgos, Cambios y Eliminados de la interfaz se reemplazan por una sola tabla, «Acciones realizadas», en el orden en que ocurrió cada acción, con el paso, la acción realizada y todas las columnas del registro. La columna Archivo solo aparece cuando se procesan varios archivos. También queda en la nueva hoja «Acciones» del log (las hojas Hallazgos, Cambios y Eliminados se conservan).
- Los archivos generados conservan el nombre del archivo original y agregan al final `_E01_procesado` o `_E01_log`, sin fecha (antes `E01_ety_cleaning_procesado_<fecha>`). Si ya existe un archivo con ese nombre en `output/`, se agrega `_1`, `_2`, …
- Etapa 1, paso 7: eliminación de duplicados entre registros con Diferencia 0 (al centavo) y el mismo Comprobante, según los casos 2.1 a 2.4 (reglas DUP-101 y DUP-102). La revisión de comprobantes repetidos (VAL-101) pasa a ejecutarse después, para marcar solo los que siguen repetidos.
- Etapa 1, paso 7: los casos 2.1 y 2.2 no comparan FECHA DE PAGO (D), Asiento (L), LNP (N) ni Nº Sec Doc (Q); una diferencia solo en esas columnas ya no deja el grupo en el caso 2.4.
- `AuditLog.step_summary()` (antes privado) para agregar detalle a un paso sin perder su resumen automático.
- `AuditLog.step`, `note` y `finish_step` para declarar los pasos; el resultado de cada paso se calcula a partir de lo registrado.

## 0.1.0 – Arquitectura base

- Ejecutor con el flujo estándar de una etapa: verificación de entradas, lectura, validación estricta de estructura, procesamiento y construcción de resultados.
- Lectura de Excel con columnas internas de origen (archivo y fila) y validación de hoja, encabezados y columnas.
- Registro de auditoría (`AuditLog`) con cambios, hallazgos y eliminaciones, individuales y en bloque.
- Funciones comunes de limpieza y conversión: textos, números (formato colombiano y estadounidense), fechas (día/mes), códigos y duplicados.
- Archivo de salida con formato estándar y resaltado de hallazgos; log en Excel con hojas Resumen, Hallazgos, Cambios y Eliminados.
- Interfaz Streamlit, línea de comandos y scripts de inicio para Windows y macOS.
- Pruebas unitarias y estructura para pruebas con casos históricos.
- Aún no hay etapas registradas.
