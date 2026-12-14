# Etapa 4 – Integración al Detalle de pago

Objetivo: integrar la información del reporte ETY procesado en la Etapa 3 al archivo **Detalle de pago**. La etapa genera un archivo con la misma estructura y el mismo formato del Detalle de pago, que el usuario importa después manualmente a ese archivo.

**Estado actual:** se carga y valida el reporte ETY y se genera el archivo con la estructura y el formato del Detalle de pago, con los valores de 16 columnas del ETY copiados fila por fila, 5 columnas con valores fijos, VALIDACION calculada con la fórmula de Diferencia y CONTRATO con la fórmula del Detalle de pago. Las demás columnas se agregarán cuando se especifiquen.

## Archivo de entrada

### Reporte ETY procesado en la Etapa 3

| Elemento | Valor esperado |
| --- | --- |
| Archivo | El reporte ETY de pagos procesado en la Etapa 3 (por ejemplo `ETY_CAM_PAGOS_3_AP656-38426564_E03_procesado.xlsx`) |
| Cantidad | Un archivo por procesamiento |
| Hoja | La primera hoja del archivo (el nombre no se valida) |
| Fila de encabezados | 1 |
| Datos | Desde la fila 2 |
| Nombre | Debe contener `E03_procesado`, en cualquier parte (sin distinguir mayúsculas). Si no, se advierte («¿Está seguro de que es el reporte ETY procesado en la Etapa 3?») pero no se detiene |

Columnas obligatorias (25), exactamente en este orden (las mismas que deja la Etapa 3):

Beneficiario Pago, Identificación, Tercero Principal, FECHA DE PAGO, VR. BRUTO, VR. RTEFTE,
VR. RETEIVA, VR. RETEICA, VR. TASAS, Importe, Diferencia, Asiento, Descripción, LNP, Comprobante,
Documento, Nº Sec Doc, Más Info, Dpto, Cd Fnd, Subfideicomiso, Cuenta, Proy, Producto, Programa.

### Ejecución presupuestal (opcional)

| Elemento | Valor esperado |
| --- | --- |
| Archivo | La Ejecución presupuestal (por ejemplo `Ejecución Presupuestal.xlsx`) |
| Cantidad | Uno o ninguno: es opcional. Sin ella se procesa el ETY sin la validación VAL-401 |
| Hoja | La primera hoja del archivo (en el de referencia, «Detalle Comprometido»; el nombre no se valida) |
| Fila de encabezados | 1 |
| Datos | Desde la fila 2 |
| Lectura | Rápida (solo valores), porque tiene unas 23.000 filas |

Si se carga, debe tener la estructura del archivo de referencia: las 33 columnas, exactamente en este orden (los saltos de línea de los encabezados se leen como un espacio). Se valida apenas se carga, con las mismas reglas EST-001 a EST-008 del ETY; si no cumple, los errores aparecen debajo de su campo y no se puede procesar.

ITEM, ID SOLICITUD, TERCERO, IDENTIFICACION, CONTRATO, AÑO CONTRATO, DDP (FIDUCOLDEX), CDP (FCP 2018),
Fecha CDP (FCP 2018), CRP (FCP 2018), Fecha CRP (FCP 2018), CDP (FCP 2019), Fecha CDP (FCP 2019),
CRP (FCP 2019), Fecha CRP (FCP 2019), FUENTE DE RECURSOS FIN_FOR_004, RESOLUCION, SUBCUENTA, COD SUBCTA,
ORIGEN RECURSOS, DETALLE OTROS RECURSOS, POA-PPO (2), VIGENCIA RECURSOS, COD. LÍNEA DE ACCIÓN,
LÍNEA DE ACCIÓN, COD. ACTIVIDAD, ACTIVIDAD, COD. META, META, Corresponde al 15% de los recursos del
Impuesto al Carbono según Ley 1955 de 2019 - Artículo 10?, TOTAL COMPROMETIDO, TOTAL PAGADO,
PENDIENTE POR PAGAR.

### Entradas contables (opcional)

| Elemento | Valor esperado |
| --- | --- |
| Archivo | Las entradas contables del módulo GL (por ejemplo `ENTRADAS_CONTABLES_GL_CONTB-39063351.xlsx`) |
| Cantidad | Uno o ninguno: es opcional. Sin él se procesa el ETY sin la validación VAL-402 |
| Hoja | La primera hoja del archivo (en el ejemplo, `sheet1`; el nombre no se valida) |
| Fila de encabezados | Se busca: la primera de las primeras 30 filas que tiene las columnas exigidas. En el ejemplo es la fila 6; las anteriores (título, fechas, unidad de negocio, contabilidad) son de título y no se leen |
| Lectura | Rápida (solo valores), porque tiene unas 31.000 filas |

Solo se exigen las dos columnas que se usan: **Descripción Cuenta Alternativa** (columna L en el ejemplo) y **Ref** (columna X), en cualquier posición. Las demás (unas 34) se aceptan. Se valida apenas se carga; si le falta alguna de las dos, el error aparece debajo de su campo y no se puede procesar.

## Reglas

### Paso 1 – Validación de estructura (implementado)

El reporte se valida apenas se carga. Si no cumple, los errores aparecen debajo de su campo, Procesar queda deshabilitado y, si se procesa por la línea de comandos, se detiene sin generar resultados.

| Código | Validación |
| --- | --- |
| EST-007 | Se cargó exactamente un reporte ETY |
| — | Advertencia (no detiene): el nombre del reporte no contiene `E03_procesado` |
| EST-001 | El archivo se puede abrir como Excel (.xlsx) |
| EST-003 | Tiene las 25 columnas en la fila 1 (si los encabezados están en otra fila, se indica en cuál) |
| EST-004 | No tiene columnas adicionales |
| EST-005 | No tiene encabezados repetidos |
| EST-006 | No tiene columnas con datos sin encabezado |
| EST-008 | Las columnas están en el orden en que las deja la Etapa 3 (se indica la primera posición distinta) |

### Paso 2 – Archivo con el formato del Detalle de pago (TRA-401, implementado)

Se genera el archivo de salida con la estructura y el formato del Detalle de pago (tomados de `DetallePagoEjemploFormato.xlsx`), con una fila por cada registro del reporte ETY, en el mismo orden.

### Paso 3 – Copia de los datos del ETY (TRA-402, implementado)

El prefijo «656-» se agrega a cada Comprobante no vacío (si ya lo trae, no se repite); los vacíos quedan vacíos.

Debajo de los encabezados, los valores del reporte ETY se copian fila por fila, **sin modificarlos**, según esta correspondencia:

| Reporte ETY | Detalle de pago |
| --- | --- |
| B (Identificación) | B (IDENTIFICACION) |
| C (Tercero Principal) | C (TERCERO) |
| D (FECHA DE PAGO) | D (FECHA_DE_PAGO) |
| E (VR. BRUTO) | E (VR_BRUTO) |
| F (VR. RTEFTE) | F (VR_RTEFTE) |
| G (VR. RETEIVA) | G (VR_RETEIVA) |
| H (VR. RETEICA) | H (VR_RETEICA) |
| I (VR. TASAS) | I (VR_TASAS) |
| J (Importe) | J (VR_NETO) |
| L (Asiento) | L (ASIENTO) |
| O (Comprobante) | M (COMPROBANTE), con el prefijo «656-» (`00153414` → `656-00153414`) |
| Q (Nº Sec Doc) | N (NO_SEC_DOC) |
| R (Más Info) | V (CONCEPTO) |
| U (Subfideicomiso) | Q (SUBFIDEICOMISO) |
| V (Cuenta) | S (CUENTA) |
| Y (Programa) | AA (PROGRAMA) |

IDENTIFICACION, SUBFIDEICOMISO y CUENTA se escriben como **número** (el ETY los trae como texto), para que Excel no la marque como «Número almacenado como texto»; lo que se ve no cambia. Solo se convierten los valores con únicamente dígitos y sin ceros a la izquierda; los demás (por ejemplo, con guion) se copian como texto y el log indica cuántos son.

Las fechas y los valores se copian como fecha y número; se ven con el formato de la columna destino del Detalle de pago (fecha `d/mm/aaaa` y contabilidad en pesos), no con el del ETY. Las demás columnas del Detalle de pago quedan vacías (con su formato y bordes). El log de ejecución indica cuántos registros se copiaron.

### Paso 4 – Valores fijos (TRA-405, implementado)

A todos los registros se les asignan los mismos valores que tienen todos los registros del Detalle de pago:

| Columna | Valor |
| --- | --- |
| W (FIDUCIARIA_QUE_EFECTUO_EL_PAGO) | FIDUPREVISORA |
| AB (GL) | 656 (número) |
| AC (Q_PAGOS) | 1 (texto, como en el Detalle de pago, cuya columna tiene formato de texto) |
| AE (AMORTIZACION_ANTICIPO) | 0 (se ve como «$ -» por el formato de contabilidad) |
| AF (MULTA) | 0 (se ve como «$ -») |

### Paso 5 – RANGO (TRA-411, implementado)

A todos los registros se les asigna en la columna AH (RANGO) el año en que se genera el archivo (el del día en que se presiona Procesar), como número. Por ejemplo, un archivo generado el 13 de noviembre de 2026 lleva 2026 en todos los registros.

### Paso 5.1 – INFORME_SEMANAL (TRA-415, implementado)

A todos los registros se les asigna en la columna X (INFORME_SEMANAL) el número de la semana que el usuario escribe en el campo «Número de la semana (INFORME_SEMANAL)», debajo del campo «PAC vigente» (en la CLI, `--param weekly_report 1010`). Se escribe como texto, tal como lo digita el usuario, para conservar los ceros a la izquierda (por ejemplo, 1010 o 0010); la columna tiene formato de texto.

- Es obligatorio en **cada** procesamiento: a diferencia del PAC vigente, la herramienta no lo guarda ni lo propone la próxima vez. El campo empieza vacío y se vacía con «Nuevo procesamiento».
- Mientras el campo esté vacío, Procesar queda deshabilitado (sin mensaje adicional, para no saturar la pantalla).
- El log de ejecución indica el número usado.

### Paso 6 – TIPO_DE_PAGO y NO_BENEFICIARIOS (TRA-412, implementado)

Se busca en CONCEPTO (columna V) la expresión `BENEF_<número de beneficiarios>_`:

| CONCEPTO | TIPO_DE_PAGO (T) | NO_BENEFICIARIOS (U) |
| --- | --- | --- |
| Contiene la expresión con más de 1 beneficiario (`..._BENEF_4_...`, `BENEF_14_`, `BENEF_657_`) | MASIVO | El número (4, 14, 657) |
| Contiene `BENEF_1_` (un solo beneficiario) | INDIVIDUAL | 1 |
| No la contiene (o está vacío) | INDIVIDUAL | 1 |

La expresión se busca exactamente así: «BENEF» en mayúsculas, con «_» antes y después del número. NO_BENEFICIARIOS se escribe como número. El log de ejecución indica cuántos pagos son masivos y cuántos individuales.

### Paso 7 – PERIODO_DE_COBRO (TRA-414, implementado)

PERIODO_DE_COBRO (columna Y) se calcula en la herramienta a partir de CONCEPTO (columna V) y se escribe como texto, no como fórmula de Excel:

1. Se toma CONCEPTO hasta «AUTORIZACION» (lo que sigue, como «AUTORIZACION DE PAGO_20260320…» o la factura, no se mira), sin distinguir mayúsculas ni tildes, y los separadores `_ - * ' / . ,` se toman como espacios.
2. Se buscan los meses como palabra suelta, por su nombre completo o su abreviatura de 3 letras (`FEBRERO` o `FEB`). Pueden ir pegados a números (`julio2026`), pero no a otras letras: «PAGO» no es agosto ni «MAYOR» es mayo.
3. El mes inicial es el que aparece primero y el final, el que aparece último.
4. El año es el primer número de 2000 a 2099 que aparece después del mes final. Si CONCEPTO no trae año (`1-2-SEPTIEMBRE`), se usa el de FECHA_DE_PAGO.

| CONCEPTO (parte del periodo) | PERIODO_DE_COBRO |
|---|---|
| `PERIODO_14-31-ENERO-2026` | Enero de 2026 |
| `PERIODO __01 FEB - 28 FEB 2026__` | Febrero de 2026 |
| `PERIODO __DEL 01 AL 31 DE MARZO DEL 2026__` | Marzo de 2026 |
| `JURIDICO_6_febrero_2026 al 6_marzo_2026` | Febrero a Marzo de 2026 |
| `JURIDICO_16_marzo_2026 al 30_junio_2026` | Marzo a Junio de 2026 |
| `PERIODO_1-2-SEPTIEMBRE` (sin año, pagado en 2026) | Septiembre de 2026 |

Si CONCEPTO no menciona ningún mes (por ejemplo, un pago masivo `..._BENEF_190_...` o un mes mal escrito como `MAARZZO`), o no trae año y FECHA_DE_PAGO está vacía, la celda queda vacía y el log de ejecución lo indica con ✗, para completarla manualmente. El log también indica en cuántos registros el año se tomó de FECHA_DE_PAGO.

Con el Detalle de pago de ejemplo (742 registros) el resultado coincide con el valor digitado en 732. Las diferencias son errores de digitación del ejemplo («FEBRERO DE 2026», «Abrilde», doble espacio, «Marzo Junio» sin «a»), un CONCEPTO con el mes mal escrito, un periodo de marzo a junio registrado como «Marzo de 2026» y tres registros con CONCEPTO de mayo registrados como «Junio de 2026».

Un periodo que cruza de un año a otro (diciembre a enero) se escribe con un solo año, el que sigue al mes final («Diciembre a Enero de 2026»); el ejemplo no tiene casos así.

### Paso 8 – NOMBRE_SUBFIDEICOMISO_PAGO (TRA-407, implementado)

La columna R (NOMBRE_SUBFIDEICOMISO_PAGO) se llena según el SUBFIDEICOMISO (columna Q) de cada registro, con esta relación (`SUBTRUST_NAMES` en `config.py`):

| Subfideicomiso | Nombre |
| --- | --- |
| 1001 | REINCORPORACION |
| 1002, 2016, 2030, 2032, 2033 | PROGRAMAS DE DESARROLLO CON ENFOQUE TERRITORIAL -PDET |
| 1003, 2045 | SUSTITUCION |
| 1004 | PRIMERA INFANCIA ICBF |
| 1005 | TEJIENDO PAZ - FUNCIONAMIENTO |
| 1006 | JUSTICIA ESPECIAL PARA LA PAZ |
| 1007 | IMPLEMENTACION |
| 1008 | AGENCIA NACIONAL DE TIERRAS |
| 1009 | SOCIEDAD DE ACTIVOS ESPECIALES - SAE |
| 2010 | HERENCIA COLOMBIA |
| 2011 | COLOMBIA SOSTENIBLE |
| 2013 | BID PRESTAMO |
| 2017 | AMBIENTE Y DESARROLLO SOSTENIBLE |
| 2018, 2022, 2025, 2026 | BID FACILIDAD |
| 2019, 2034, 2043 | AGENCIA NACIONAL DE TIERRAS (2) |
| 2020, 2036 | KFW |
| 2021 | AFD |
| 2023 | VISION AMAZONIA |
| 2024 | NIÑEZ Y ADOLESCENCIA ICBF |
| 2027 | ZONA ZEII CATATUMBO |
| 2028, 2031, 2035 | CATASTRO MULTIPROPOSITO |
| 2029 | ZONA ZEII CATATUMBO - CATASTRO |
| 2038 | AGENCIA DE DESARROLLO RURAL - ADR |
| 2039 | MINISTERIO DE AGRICULTURA Y DESARROLLO RURAL |
| 2041 | ACCIONES COMUNITARIAS Y RESTAURATIVAS -ARN |
| 2042, 2048, 2049, 2054 | SERVICIO SOCIAL PARA LA PAZ |
| 2044 | ATENCION INTEGRAL DE LAS VICTIMAS |
| 2047 | MINISTERIO DE TRABAJO |

Los nombres se escriben sin espacios al final (en el Detalle de pago el mismo nombre aparece con y sin espacio final, y Excel los tomaría como valores distintos). Si el Subfideicomiso no está en la relación o está vacío, la celda queda vacía y el log de ejecución lo indica con ✗, para completarla manualmente. No detiene el proceso.

### Paso 9 – RECURSOS (TRA-408, implementado)

La columna Z (RECURSOS) se llena según el SUBFIDEICOMISO (columna Q) de cada registro, con esta relación (`SUBTRUST_RESOURCES` en `config.py`):

| Subfideicomiso | Recursos |
| --- | --- |
| 1001, 1002, 1003, 1004, 1005, 1006, 1007, 1008, 1009, 2010, 2011, 2017, 2019, 2024, 2031, 2041, 2042 | PAC vigente (por ejemplo, PAC JULIO 2026) |
| 2013 | PAC BID PRESTAMO SEP2019 |
| 2016 | CENIT |
| 2018, 2022, 2025, 2026 | BID FACILIDAD |
| 2020 | KFW |
| 2021 | AFD |
| 2023 | VISIÓN AMAZONIA |
| 2027, 2028, 2029, 2030, 2032, 2033 | FONDO PAZ |
| 2034 | OTROS RECURSOS ANT |
| 2035 | CONVENIO IGAC 1231-23 |
| 2036 | CONVENIO ART-KFW |
| 2038 | CONVENIO ADR 1141-24 |
| 2039 | CONVENIO MADR 2403-25 |
| 2043 | CONVENIO ANT 2428-24 |
| 2044 | CONVENIO UARIV 2420-24 |
| 2045 | CONVENIO RENHACEMOS |
| 2047 | MIN TRABAJO 1638 -25 |
| 2048 | CONVENIO 1566-25 MEN |
| 2049 | CONVENIO 1675 -25 DAFP |
| 2054 | CONVENIO 764-26 MEN |

**Excepción por Programa.** Si el PROGRAMA (columna AA) del registro es uno de estos, RECURSOS toma este valor y no el de su Subfideicomiso (`PROGRAM_RESOURCES` en `config.py`). Con cualquier otro Programa, o sin Programa, se aplica la relación por Subfideicomiso.

| Programa | Recursos |
| --- | --- |
| 0001, 0002 | PAC vigente |
| 0005 | RENDIMIENTOS |
| 0016 | CLAUSULA DE APREMIO |

El Programa se compara como código, con sus ceros a la izquierda («1» no es «0001»). El log de ejecución indica cuántos registros tomaron el valor por la excepción.

El PAC vigente cambia con el tiempo (PAC JULIO 2026, PAC NOVIEMBRE 2026, PAC ENERO 2027…), así que no está fijo en el código: el usuario lo escribe en el campo «PAC vigente» de la interfaz antes de procesar (en la CLI, `--param current_pac "PAC NOVIEMBRE 2026"`). La herramienta propone el último valor usado (guardado en `parametros.json`, en la carpeta de la herramienta) o, la primera vez, el de `PARAMETERS` en `config.py`. En las relaciones, la marca `CURRENT_PAC` se reemplaza por ese valor. El log de ejecución indica el PAC usado; si el campo está vacío, no se puede procesar. Si el Subfideicomiso no está en la relación o está vacío, la celda queda vacía y el log de ejecución lo indica con ✗, para completarla manualmente. No detiene el proceso.

### Paso 10 – FUENTE_DE_RECURSOS (TRA-406, implementado)

La columna AG (FUENTE_DE_RECURSOS) se llena según el SUBFIDEICOMISO (columna Q) de cada registro, con esta relación (`FUNDING_SOURCES` en `config.py`):

| Fuente | Subfideicomisos |
| --- | --- |
| PGN | 1001, 1002, 1003, 1004, 1005, 1006, 1007, 1008, 1009, 2010, 2011, 2013, 2017, 2019, 2024, 2031, 2041, 2042 |
| OTROS | 2016, 2018, 2020, 2021, 2022, 2023, 2025, 2026, 2027, 2028, 2029, 2030, 2032, 2033, 2034, 2035, 2036, 2038, 2039, 2043, 2044, 2045, 2047, 2048, 2049, 2054 |

**Excepción por Programa.** Si el PROGRAMA (columna AA) del registro es uno de estos, FUENTE_DE_RECURSOS toma este valor y no el de su Subfideicomiso (`PROGRAM_FUNDING_SOURCES` en `config.py`). Con cualquier otro Programa, o sin Programa, se aplica la relación por Subfideicomiso. Es la misma excepción de RECURSOS (paso 8).

| Programa | Fuente |
| --- | --- |
| 0001, 0002 | PGN |
| 0005, 0016 | OTROS |

Si el Subfideicomiso no está en la relación o está vacío (y el Programa no tiene excepción), la celda queda vacía y el log de ejecución lo indica con ✗ (cuántos registros y qué Subfideicomisos), para completarla manualmente. No detiene el proceso.

### Paso 11 – VALIDACION (TRA-403, implementado)

La columna K (Diferencia) del ETY corresponde a K (VALIDACION). En el ETY, Diferencia es una fórmula de Excel (regla TRA-101 de la Etapa 1) y su resultado no queda guardado en el archivo mientras no se abra y guarde en Excel, así que su valor no se puede copiar. VALIDACION se escribe en cada fila con la misma fórmula sobre las columnas copiadas: `=E2-F2-G2-H2-I2-J2` (VR_BRUTO − VR_RTEFTE − VR_RETEIVA − VR_RETEICA − VR_TASAS − VR_NETO), igual a la del Detalle de pago. El resultado aparece al abrir el archivo en Excel, con formato de contabilidad en pesos.

### Paso 12 – CONTRATO (TRA-404, implementado)

Una vez copiado CONCEPTO, la columna O (CONTRATO) se escribe en cada fila con la misma fórmula del Detalle de pago (`DetallePagoEjemploFormato.xlsx`), sobre CONCEPTO de la misma fila. Toma el número que sigue a «CONTRATO» (`..._CONTRATO_303-2026_...` → `303`). El resultado aparece al abrir el archivo en Excel. Si CONCEPTO no contiene «CONTRATO», Excel muestra `#¡VALOR!`, igual que en el Detalle de pago.

### Paso 12.1 – CONTRATO GV para los desplazamientos (TRA-416, implementado)

Si CONCEPTO contiene **DESPLAZAMIENTO** (sin distinguir mayúsculas ni tildes), CONTRATO toma el valor **GV** en lugar de la fórmula, **siempre**, aunque CONCEPTO traiga un número de contrato (`DS_1_303_CONTRATO_303-2026_DESPLAZAMIENTO` → GV, no 303). Lo pidieron los usuarios del proceso. El término y su valor están en `FORCED_CONTRACT_BY_CONCEPT` de `config.py`.

- Como GV no es un número, VIGENCIA (paso 14) queda vacía, CONTRATO_2 muestra `GV-` y no se buscan fuentes en la Ejecución presupuestal (paso 16).
- Cada CONTRATO asignado queda en Acciones como valor modificado, con lo que habría mostrado la fórmula como valor anterior (`#¡VALOR!` o el número de contrato). El log de ejecución indica cuántos registros se asignaron y en cuántos la fórmula sí encontraba un contrato.

### Paso 13 – CONTRATO según CONCEPTO cuando la fórmula da #¡VALOR! (TRA-413, implementado)

En los registros donde la fórmula de CONTRATO da `#¡VALOR!`, se busca en CONCEPTO cada uno de estos términos (`CONTRACT_BY_CONCEPT` en `config.py`). Si CONCEPTO contiene uno, el CONTRATO toma su valor en lugar de la fórmula:

| CONTRATO | Términos en CONCEPTO |
| --- | --- |
| CP | COMPRA_PREDIO, COMPRA DEL PREDIO |
| PROVEEDORES | PROY_PROD, SUSTITUCION_ALISTAMIENTO |
| PP | SEMBRANDO_VIDA |
| SV | SUMINISTROS |
| PS | PENSION, BEPS |
| RB | RENTA BASICA, RENTA_BASICA, ASIGNACION UNICA, ASIGNACION_UNICA, ASIGNACION MENSUAL, ASIGNACION_MENSUAL, COMPARECIENTES, INGRESO BASICO, INGRESO_BASICO |
| PROMOTORES | DAPRE, DAFP |
| DECRETO | RENHACEMOS, RENHA |
| PF | SUSTITUCION_ASISTENCIA ALIMENTARIA INMEDIATA |
| ATENCIÓN DIFERENCIAL | SUSTITUCION_ATENCIÓN DIFERENCIAL |
| POLIZA | POLIZAS_CONTRATO |
| CM | CAJA_MENOR, CAJA MENOR |
| PIDAR | ADR_PROY_PROD_PIDAR, ADR__PROY_PROD_PIDAR |

- La búsqueda no distingue mayúsculas ni tildes, pero sí los guiones bajos y los espacios: `RENTA_BASICA` y `RENTA BASICA` son términos distintos (por eso se listan los dos), y `RENTA-BASICA` no coincide con ninguno.
- Si CONCEPTO contiene varios términos, gana el más largo, es decir, el más específico: `ADR_PROY_PROD_PIDAR` → PIDAR, aunque también contenga `PROY_PROD`. Con el mismo largo, gana el primero de la tabla.
- Si no contiene ninguno, la celda conserva la fórmula y Excel sigue mostrando `#¡VALOR!`, para que el usuario lo ajuste manualmente. El log de ejecución indica con ✗ cuántos registros quedaron así.
- Cada CONTRATO asignado queda en Acciones como valor modificado (`#¡VALOR!` → valor).
- No se aplica a los registros con DESPLAZAMIENTO, que ya tienen GV (paso 12.1).
- Como el valor asignado no es un número, VIGENCIA (paso 14) queda vacía en esos registros y CONTRATO_2 muestra el valor seguido del guion (por ejemplo `RB-`).

### Paso 14 – VIGENCIA (TRA-409, implementado)

La columna P (VIGENCIA) se llena así:

1. El CONTRATO (columna O) debe ser un número. Si está vacío, o es alfabético o alfanumérico (por ejemplo `#¡VALOR!` o `CONTRATOS`), VIGENCIA queda en blanco.
2. Si es un número, se busca en CONCEPTO (columna V) la expresión `CONTRATO_<número de contrato>-<vigencia>` y se toma la vigencia: `CONTRATO_1345-2025` → 2025, `CONTRATO_218-2026` → 2026, `CONTRATO_8-2024` → 2024, `CONTRATO_008-2026` → 2026. Si CONCEPTO no tiene esa expresión con el mismo número de contrato, VIGENCIA queda en blanco.

La vigencia se escribe como número. Como CONTRATO es una fórmula de Excel y la herramienta no calcula fórmulas, su resultado se obtiene repitiendo en la herramienta los mismos pasos de la fórmula (`contract_number` en `process.py`); si la fórmula de CONTRATO cambia, hay que actualizar también esa función. El log de ejecución indica en cuántos registros se asignó y en cuántos quedó vacía, y por qué.

### Paso 15 – CONTRATO_2 (TRA-410, implementado)

Después de asignar VIGENCIA, la columna AD (CONTRATO_2) se escribe en cada fila con la misma fórmula del Detalle de pago (`DetallePagoEjemploFormato.xlsx`): `=+CONCATENATE(O2,"-",P2)`, que une CONTRATO y VIGENCIA con un guion (`303` y `2026` → `303-2026`). El resultado aparece al abrir el archivo en Excel. Si VIGENCIA quedó en blanco, Excel muestra el CONTRATO seguido del guion (por ejemplo `#¡VALOR!` o `CONTRATOS-`), igual que en el Detalle de pago.

### Paso 16 – Fuentes de recursos de la Ejecución presupuestal (VAL-401, implementado)

Solo si se cargó la Ejecución presupuestal. Su objetivo es identificar contratos con más de una fuente de recursos.

1. Por cada registro con CONTRATO numérico (columna O, el resultado de su fórmula) y VIGENCIA (columna P), se buscan en la Ejecución presupuestal los registros con el mismo CONTRATO (columna E) y AÑO CONTRATO (columna F) y PENDIENTE POR PAGAR (columna AG) **mayor que 0**. El contrato y el año se comparan como número (303, «303» y 0303 son el mismo); un PENDIENTE POR PAGAR vacío, en 0, negativo o que no es un número no cuenta.
   **Caso especial:** los registros con la fuente **CLAUSULAS DE APREMIO** se incluyen sin importar su PENDIENTE POR PAGAR (aunque sea 0, negativo o esté vacío). La fuente se compara sin mayúsculas, tildes ni espacios sobrantes (`ALWAYS_INCLUDED_SOURCES` en `config.py`).
2. Si se encuentra uno o varios, la columna nueva **FUENTES_EJECUCION_PRESUPUESTAL**, a la derecha de RANGO, toma los nombres distintos de sus fuentes de recursos (FUENTE DE RECURSOS FIN_FOR_004, columna P), sin repetir, en el orden en que aparecen y separados por coma, aunque se encuentre un solo registro: `PGN`, `PGN, FONDO PAZ (CONVENIO 736-2022)`. No se indica cuántos registros hay de cada fuente.
3. Si no se encuentra ninguno, o el registro no tiene CONTRATO numérico o VIGENCIA, la celda queda vacía; el log de ejecución solo indica cuántos.
4. El log de ejecución lista con ✗ los contratos con más de una fuente, para revisarlos.

Si no se carga la Ejecución presupuestal, la columna no se agrega y el log lo indica.

### Paso 17 – Multas en las Entradas contables (VAL-402, implementado)

Solo si se cargaron las Entradas contables. Su objetivo es identificar los pagos con multas o mora registradas en contabilidad.

1. Se toman los registros de las Entradas contables cuya **Descripción Cuenta Alternativa** es **MULTAS Y MORA**, sin distinguir mayúsculas, tildes ni espacios sobrantes. Otras descripciones, como MULTAS Y SANCIONES PROCESOS, no cuentan (`PENALTY_DESCRIPTIONS` en `config.py`).
2. Por cada registro del Detalle de pago se busca su COMPROBANTE en la columna **Ref** de esos registros. Se comparan sin el prefijo «656-» y sin ceros a la izquierda (`656-00161172` y `00161172` son el mismo). Un Ref que no es un comprobante (por ejemplo, el contrato `1322-2023`) no coincide con ninguno.
3. Si se encuentra, la columna nueva **MULTAS_ENTRADAS_CONTABLES**, a la derecha de todas, dice `MULTAS Y MORA`. Si no, queda vacía.
4. El log de ejecución indica cuántos registros se marcaron y lista con ✗ sus comprobantes, para revisarlos.

Si no se cargan las Entradas contables, la columna no se agrega y el log lo indica.

## Archivo de salida

- Hoja `Hoja1` con las 34 columnas del Detalle de pago, en este orden: ITEM, IDENTIFICACION, TERCERO, FECHA_DE_PAGO, VR_BRUTO, VR_RTEFTE, VR_RETEIVA, VR_RETEICA, VR_TASAS, VR_NETO, VALIDACION, ASIENTO, COMPROBANTE, NO_SEC_DOC, CONTRATO, VIGENCIA, SUBFIDEICOMISO, NOMBRE_SUBFIDEICOMISO_PAGO, CUENTA, TIPO_DE_PAGO, NO_BENEFICIARIOS, CONCEPTO, FIDUCIARIA_QUE_EFECTUO_EL_PAGO, INFORME_SEMANAL, PERIODO_DE_COBRO, RECURSOS, PROGRAMA, GL, Q_PAGOS, CONTRATO_2, AMORTIZACION_ANTICIPO, MULTA, FUENTE_DE_RECURSOS, RANGO. Si se carga la Ejecución presupuestal, además FUENTES_EJECUCION_PRESUPUESTAL (columna AI, regla VAL-401). Si se cargan las Entradas contables, al final MULTAS_ENTRADAS_CONTABLES (regla VAL-402).
- Encabezados: Calibri 11 en negrita, letra blanca sobre azul (verde en VIGENCIA y PROGRAMA), centrados, con ajuste de texto y bordes finos; fila de 58 de alto.
- Anchos de columna iguales a los del Detalle de pago.
- Formatos de celda de cada columna (en las filas copiadas y en la columna completa, para los datos que se agreguen): ITEM con número entero, FECHA_DE_PAGO como fecha (`d/mm/aaaa`), los valores (VR_BRUTO a VALIDACION, AMORTIZACION_ANTICIPO y MULTA) con formato de contabilidad en pesos, Q_PAGOS como texto y las demás generales; Calibri 11 y centrados, salvo TERCERO, VR_BRUTO a VR_NETO y CONCEPTO.
- Como en todas las etapas, la fila de encabezados queda inmovilizada y con filtros.
- Nombre: el del reporte ETY con `E03_procesado` cambiado por `E04_procesado` (`ETY_sept_E03_procesado.xlsx` → `ETY_sept_E04_procesado.xlsx`); el log, con `E04_log`.

La configuración de este formato está en `OUTPUT_LAYOUT` (`config.py`). El archivo de ejemplo no se guarda en el repositorio porque contiene datos reales.

## Tareas manuales

- Revisar los contratos con más de una fuente de recursos en la Ejecución presupuestal (columna FUENTES_EJECUCION_PRESUPUESTAL, listados en el log).
- Revisar los pagos marcados con MULTAS Y MORA (columna MULTAS_ENTRADAS_CONTABLES, listados en el log).
- Completar las columnas que la herramienta deja vacías e importar el archivo generado al Detalle de pago.
- Completar el PERIODO_DE_COBRO de los registros en que queda vacío (CONCEPTO sin mes reconocible) y revisar los periodos que cruzan de un año a otro.
- Ajustar el CONTRATO de los registros que siguen mostrando `#¡VALOR!` (CONCEPTO sin ninguno de los términos de la regla TRA-413).

## Pendiente por especificar

- Cómo se llenan las demás columnas del Detalle de pago (incluida la fórmula de ITEM del ejemplo).
