# Etapa 5 – Análisis de la generación de los archivos de las subcuentas

> Documento técnico y funcional, insumo para especificar e implementar la Etapa 5. Las reglas marcadas **Decidido** fueron confirmadas por el usuario de negocio el 9 de diciembre de 2026; las demás **no se implementan hasta que se confirmen** (sección 9). No contiene valores ni nombres de personas de los archivos reales.

## 1. Alcance y método

**Ejemplo analizado:** cierre de octubre de 2026 (carpeta `10.Octubre`): los 5 archivos globales (`Ejecución POA 2018 - OCTUBRE-31-26.xlsx` … `Ejecución PPO 2022 - 2030 - OCTUBRE-31-26.xlsx`) y los 25 archivos de subcuenta generados con ellos (`… 31-10-26.xlsx`). Complementa el análisis anterior de PDET (octubre → noviembre).

**Método** (pensado para no abrir archivos pesados en Excel ni cargar todo en memoria):

1. Inventario de cada libro con python-calamine (lectura rápida de valores) y del contenido del ZIP del `.xlsx` (qué parte pesa).
2. Para cada pestaña de periodo de cada subcuenta, búsqueda automática de la pestaña global más parecida comparando todas las celdas con valor contra **todas** las pestañas de los 5 globales (similitud = celdas iguales / celdas con valor en alguno de los dos). La mejor coincidencia queda muy por encima de la segunda (≈ 0,99 frente a ≈ 0,6), así que el emparejamiento es inequívoco.
3. Clasificación de cada diferencia de celda (fecha de reporte, firma, celda fuera de la tabla, número distinto, texto distinto, celda solo en uno).
4. Lectura de las fórmulas directamente del XML de cada pestaña (sin openpyxl), contando las que apuntan a otras pestañas o a otros libros.
5. Lectura de encabezados y valores distintos de las pestañas de detalle.

## 2. Hallazgo principal

Un archivo de subcuenta se arma así:

| Parte del archivo de la subcuenta | De dónde sale | Cómo |
| --- | --- | --- |
| Pestañas de periodo (`POA 2018` … `PPO 2022 - 2026`) | La pestaña de la subcuenta en cada archivo global | Copia de la pestaña completa (formato y valores); las fórmulas que apuntan a pestañas auxiliares del global quedan como valores |
| `Detalle POA - PPO` / `Detalle PPO` | La base de ejecución presupuestal (la misma familia de la «Ejecución presupuestal» de la Etapa 4), filtrada por SUBCUENTA | Copia de 23 a 27 columnas, fila de totales y fila de control |
| `Detalle Pagos` (solo 4 subcuentas) | El Detalle de pago (salida de la Etapa 4), filtrado por la subcuenta | Copia de columnas, fila de total y fila de control |
| Pestañas propias (`Ejecución x Resolución`, `RENDIMIENTOS`, …) | Trabajo manual de la subcuenta | Se crean vacías (R12) |

De las 65 pestañas de periodo, 36 son **idénticas** al global salvo la fecha de reporte, la firma «Elaboró» y celdas sueltas fuera de la tabla; 6 (las de 2018) solo difieren además en una columna de control del global; 15 tienen entre 1 y 21 cifras distintas (redondeos o ajustes puntuales) y 8 tienen diferencias grandes, explicadas en la sección 5.

## 3. Archivos globales

| Periodo | Pestañas de subcuenta | Pestañas auxiliares (no se copian) | Formato |
| --- | --- | --- | --- |
| 2018 | 13 | `cierre dic`, `PGN-PPTO` | Distinto: título en la fila 2, encabezados en la fila 8, tabla desde la columna B, **valores en millones** |
| 2019 | 10 | `CONSOLIDADO 2019`, `BASE_COMPROMETIDO`, `BASE_CON_CDP` | Común |
| 2020 | 11 | `BASE_COMPROMETIDO`, `BASE_CON_CDP`, `PPT` | Común |
| 2021 | 18 | `CONSOLIDADO 2021`, `BASE_COMPROMETIDO`, `BASE_CON_CDP` | Común |
| 2022-2030 | 28 (incluye `PDET (2)` y `SUSTITUCION (2)`) | `CONSOLIDADO`, `X POA-PPO`, `X POA-PPO (2)`, `BASE_COMPROMETIDO` y `BASE_CON_CDP` (1 a 5), `Presentación` | Común, pero cada pestaña con su propio número de columnas (16 a 98) |

- Las fórmulas de las pestañas de subcuenta toman sus cifras de `BASE_COMPROMETIDO*` y `BASE_CON_CDP*` (tablas dinámicas de la base de ejecución presupuestal) y su título de `REINCORPORACIÓN`.
- Cada periodo tiene su propio conjunto de subcuentas y nombres de pestaña: el nombre de la subcuenta **no** identifica la pestaña de forma estable (`ANT2`, `HER COL`/`HECO`, `IMPLEMENTACION`/`IMPLEMENTACIÓN`, `SUSTITUCION ` con espacio en 2018, `MINISTERIO DE AGRICULTURA Y DES` recortado a 31 caracteres por Excel).
- **Por qué pesan:** los archivos 2019 a 2022-2030 guardan una caché de tabla dinámica de unos 22 MB (descomprimida) de una pestaña `BASE` que ya no existe en el libro (23.076 registros, 44 columnas). Además tienen vínculos externos a SharePoint (globales de meses anteriores y `B2_PPT0_REVISADA Oct-31-26.xlsx`).

## 4. Archivos de las subcuentas

### 4.1 Inventario y emparejamiento

`P18` … `P22` = archivo global de 2018, 2019, 2020, 2021 y 2022-2030. Entre paréntesis, la pestaña global de origen cuando el nombre no es obvio.

| Archivo (sin la fecha) | Pestañas de periodo ← pestaña global | Detalle | Otras pestañas |
| --- | --- | --- | --- |
| `POA-PPO ANT (2)` | POA 2019, POA 2020, PPO 2021, PPO 2022 - 2028 ← `ANT2` en P19–P22 | Detalle POA - PPO | |
| `POA-PPO BID FACILIDAD` | POA 2019, POA 2020, PPO 2021, PPO 2022 - 2025 ← `BID FACILIDAD` | Detalle POA - PPO | |
| `POA-PPO BID PRESTAMO` | POA 2019, POA 2020, PPO 2021, PPO 2022-2026 ← `BID PRESTAMO` | Detalle POA - PPO | |
| `POA-PPO IMPLEMENTACION` | POA 2018 … PPO 2022 - 2026 ← `IMPLEMENTACION` (`IMPLEMENTACIÓN` en P22) | Detalle POA - PPO | |
| `POA-PPO PDET` | POA 2018 … PPO 2021 ← `PDET`; PPO 2022 -2025 ← `PDET`; PPO 2023 - 2026 ← `PDET (2)` | Detalle POA - PPO | Detalle Pagos |
| `POA-PPO PRIMERA INFANCIA ICBF` | POA 2018, POA 2019, PPO 2021, PPO 2022 - 2027 ← `PRIMERA INFANCIA`; **POA 2020 sin origen** (P20 no tiene la pestaña) | Detalle PPO | |
| `POA-PPO REINCORPORACION` | POA 2018 … PPO 2022 - 2026 ← `REINCORPORACIÓN` | Detalle POA - PPO | |
| `POA-PPO SUSTITUCION` | POA 2018 … PPO 2022 - 2026 ← `SUSTITUCION` (`SUSTITUCION ` en P18); PPO 2024 - 2030 ← `SUSTITUCION (2)` | `Dealle POA - PPO` (sic) | Detalle Pagos, Ejecución x Resolución, Otros Recursos |
| `POA-PPO TEJIENDO PAZ - FUNCIONAMIENTO` | POA 2018 … PPO 2022 - 2030 ← `FUNCIONAMIENTO` | Detalle POA - PPO | |
| `PPO ACCIONES COMUNITARIAS Y RESTAURATIVAS` | PPO 2025-2026 ← P22 `ACCIONES COMUNITARIAS Y RESTAUR` | Detalle PPO | |
| `PPO ADR` | PPO 2024 - 2027 ← P22 `ADR` | Detalle PPO | Detalle Pagos |
| `PPO ADS` | PPO 2021, PPO 2022 - 2028 ← `ADS` | Detalle PPO | |
| `PPO AECID-ART COL-039-B` | `AECID-ART COL-039-B` ← P22, misma pestaña y mismo nombre | — | |
| `PPO AFD` | PPO 2022 - 2025 ← P22 `AFD` | Detalle PPO | |
| `PPO ATENCIÓN INTEGRAL DE LAS VICTIMAS` | PPO 2024 - 2027 ← P22 `ATENCION INTEGRAL DE VICTIMAS` | Detalle PPO | |
| `PPO CATASTRO MULTIPROPOSITO` | PPO 2022-2026 ← P22 `CATASTRO` | Detalle PPO | |
| `PPO HERENCIA COLOMBIA` | PPO 2021 ← P21 `HER COL`; PPO 2022 - 2028 ← P22 `HECO` | Detalle PPO | |
| `PPO KFW` | PPO 2021, PPO 2022 - 2026 ← `KFW` | Detalle PPO | |
| `PPO KFW FASE 2 Y 3` | PPO 2025 - 2026 ← P22 `KFW FASE 2 Y 3 - ART` | — | |
| `PPO MIN AGRICULTURA Y DESARROLLO RURAL` | PPO 2024-2026 ← P22 `MINISTERIO DE AGRICULTURA Y DES` | Detalle PPO | |
| `PPO MINISTERIO DE TRABAJO` | PPO 2025 - 2026 ← P22 `MINISTERIO DE TRABAJO` | Detalle PPO | |
| `PPO NIÑEZ Y ADOLESCENCIA ICBF` | PPO 2021, PPO 2022 - 2026 ← `NIÑEZ Y ADOLESCENCIA` | Detalle PPO | |
| `PPO SERVICIO SOCIAL PARA LA PAZ` | PPO 2024 - 2028 ← P22 `SERVICIO SOCIAL PARA LA PAZ` | Detalle PPO | DETALLE PAGOS, RENDIMIENTOS, Variacion Disponible |
| `PPO VISION AMAZONIA` | PPO 2021, PPO 2022 - 2026 ← `VISION AMAZONIA` | Detalle PPO | |
| `PPO ZONA ZEII CATATUMBO - CATASTRO` | PPO 2021-2025 ← P21 `CATATUMBO - CATASTRO` | Detalle PPO | |

**Pestañas globales que no alimentan ningún archivo de subcuenta en el ejemplo:** P18 `JEP`, `ADR`, `ANT`, `SAE`, `COLOMBIA SOSTENIBLE`, `PROCURADURIA`, `COOPERACION`; P19 `JEP`; P20 `KFW`, `HER COL`, `AMB Y DES`; P21 `AFD`, `CATATUMBO`, `CATASTRO`; P22 `CATATUMBO`, `JUSTICIA RESTAURATIVA - JEP`. Es decir, **la lista de pestañas de cada subcuenta no se deduce de los globales**: hay que declararla (o tomarla del archivo del mes anterior). Se esperaban unas 27 subcuentas y llegaron 25 archivos: podrían faltar JEP y CATATUMBO.

### 4.2 Nombres

- **Archivo:** `POA-PPO <subcuenta> <fecha de corte>` si tiene pestañas de 2018 a 2020; `PPO <subcuenta> <fecha de corte>` si solo tiene PPO. La fecha va como `31-10-26` en la mayoría y `31-10-2026` en tres (ANT (2), PDET, VISION AMAZONIA); PDET tiene doble espacio antes de la fecha.
- **Pestañas de periodo:** `POA <año>` (2018–2020) o `PPO <año>` (2021) y `PPO <año inicial> - <año final>` para los PPO plurianuales. El año final **es propio de cada subcuenta** (2025, 2026, 2027, 2028 o 2030) y no aparece en el nombre de la pestaña global; los espacios alrededor del guion varían (`PPO 2022 -2025`, `PPO 2022-2026`, `PPO 2022 - 2026`). Excepción: AECID conserva el nombre de la pestaña global.
- **Detalle:** `Detalle POA - PPO` (subcuentas con POA), `Detalle PPO` (solo PPO; también PRIMERA INFANCIA) y `Dealle POA - PPO` (SUSTITUCION, error de digitación).

**Decidido (R10 – nombres):** se usa el esquema del ejemplo, con un solo formato de fecha y sin los errores de digitación:

- Archivo: `POA-PPO <subcuenta> <dd-mm-aa>.xlsx` o `PPO <subcuenta> <dd-mm-aa>.xlsx` (por ejemplo `POA-PPO PDET 31-10-26.xlsx`), con un solo espacio entre las partes. Se toma `dd-mm-aa` porque es el formato de 22 de los 25 archivos.
- Pestañas de periodo: `POA <año>`, `PPO <año>` o `PPO <año inicial> - <año final>`, con un espacio a cada lado del guion (`PPO 2022 -2025` → `PPO 2022 - 2025`, `PPO 2022-2026` → `PPO 2022 - 2026`). El año final de cada subcuenta va en la configuración.
- Detalle: `Detalle POA - PPO` o `Detalle PPO` (`Dealle POA - PPO` → `Detalle POA - PPO`).

## 5. Reglas propuestas para las pestañas de periodo

**R1 – Origen.** Cada pestaña de periodo es la copia de una pestaña de un archivo global, según una tabla de configuración por subcuenta: `(archivo de subcuenta, pestaña de subcuenta) → (periodo global, pestaña global)` (la tabla 4.1). La pestaña global se busca por su nombre exacto; si no existe, la etapa se detiene con un error que nombra el archivo y la pestaña.

**R2 – Contenido.** Se copia la pestaña completa: valores, formatos, celdas combinadas, anchos y altos. Diferencias encontradas en las 64 pestañas y tratamiento propuesto:

| Diferencia | Veces | Qué pasa en el ejemplo | Propuesta |
| --- | --- | --- | --- |
| Fecha de reporte (`FECHA DE REPORTE : dd/mm/aaaa`, en 2018 `Fecha reporte: dd-mm-aaaa`) | 65 | Varias pestañas globales todavía tienen la fecha del mes anterior; en la subcuenta se escribe la del corte | Escribir la fecha de corte en la celda del rótulo, conservando su formato |
| Firma «Elaboró» | 42 | El global y la subcuenta tienen personas distintas | **Decidido:** el usuario escribe el nombre al procesar (parámetro de la etapa) y se pone en todas las pestañas |
| Sumas sueltas a la derecha de la tabla | 120 | Cifras de comprobación escritas a mano en una columna sin encabezado, a la derecha de la tabla, presentes en uno y no en el otro | **Decidido:** no se copian (R2a) |
| Columna de control del 2018 | 6 pestañas | El global tiene una columna de diferencias (ceros y centavos) sin encabezado, que no está en la subcuenta | **Decidido:** no se copia (es el mismo caso de R2a) |
| Redondeos (`-0,16`, `-0,34` → `0`) y cifras puntuales (1 a 21 celdas) | 15 pestañas, casi todas de 2022-2030 | La subcuenta tiene 0 donde el global tiene centavos negativos, o una cifra distinta | **Decidido:** los centavos negativos (valor entre −1 y 0) se llevan a 0 y se registran en el log; las demás cifras se toman del global |

**R3 – Fórmulas (Decidido: solo valores).** Las pestañas de periodo de la subcuenta conservan las fórmulas internas de la pestaña (sumas, restas) pero **no** las que apuntan a otras pestañas del global: en PDET 2021, por ejemplo, el global tiene 584 fórmulas (181 a `BASE_COMPROMETIDO`/`BASE_CON_CDP`) y la subcuenta 262 (ninguna a otra pestaña). El resultado es inconsistente porque el proceso es manual: 11 pestañas quedaron con fórmulas que apuntan al libro global (`[1]BASE_COMPROMETIDO`, vínculos externos) y muchas con `#REF!`. Todas las celdas se escriben como valores (lo que se ve en el global), con su formato. No quedan vínculos rotos ni `#REF!`.

**R4 – Escala del 2018.** En el global 2018 las cifras están en millones; las fórmulas de control de los detalles lo compensan (`'POA 2018'!K22*1000000`). La copia no cambia la escala.

**Casos que no se explican con la copia** (hay que confirmarlos con negocio):

| Pestaña de subcuenta | Similitud | Observación |
| --- | --- | --- |
| PRIMERA INFANCIA – POA 2020 | 0,64 | El global 2020 no tiene pestaña PRIMERA INFANCIA: se crea vacía (R11) |
| BID PRESTAMO – PPO 2021 | 0,77 | La subcuenta tiene una fila «TRASLADOS PPO 2022» y cifras distintas en 37 celdas |
| BID PRESTAMO – PPO 2022-2026 | 0,88 | 67 cifras distintas: las filas están corridas una posición respecto al global |
| REINCORPORACION – PPO 2022 - 2026 | 0,87 | 141 celdas distintas en la columna D: el global tiene una fila insertada más arriba |
| AECID-ART COL-039-B | 0,82 | El global tiene ceros en 160 celdas que en la subcuenta están vacías (formato que oculta ceros, o celdas borradas) |
| ATENCIÓN INTEGRAL – PPO 2024 - 2027 | 0,98 | 25 cifras distintas en las columnas J y K |
| SUSTITUCION – PPO 2022 - 2026 / 2024 - 2030 | 0,98–0,99 | Filas «TRASLADOS PPO 2024 x liberaciones» solo en la subcuenta, y 16 cifras distintas |

**Decidido:** el global es la fuente de verdad; en estos casos también se copia el global. **R11 – Pestaña de periodo sin origen (Decidido):** si la pestaña global de un periodo no existe (PRIMERA INFANCIA – POA 2020), la pestaña se crea vacía, solo con su nombre, y el log la señala con ✗ («sin fuente: conseguir la pestaña en el global de 2020»), para recordar que hay que conseguir su fuente.

**Decidido:** los totales y las filas que hoy solo están en el archivo de la subcuenta (por ejemplo «TRASLADOS PPO 2024 x liberaciones» de SUSTITUCION o los traslados de BID PRESTAMO y SERVICIO SOCIAL PARA LA PAZ en el bloque «TOTAL RECURSOS APROPIACIÓN») no se copian: el bloque se toma del global. Si deben quedar, se agregan al global.

**R2a – Sumas sueltas.** La tabla de cada pestaña ocupa desde la columna A hasta la última columna que tiene un encabezado (texto) por encima de la primera fila de `TOTAL`. Las celdas a la derecha de esa columna son sumas sueltas y no se copian; las que están debajo (bloque «TOTAL RECURSOS APROPIACIÓN», notas, «Elaboró») sí. Se verificó en las 65 pestañas del ejemplo: todas las sumas sueltas del global y de las subcuentas están en las 1 o 2 columnas siguientes a la última con encabezado (por ejemplo, la tabla de BID PRESTAMO 2021 termina en AF y las sumas sueltas están en AG). El log registra cuántas celdas se omitieron en cada pestaña.

## 6. Reglas propuestas para el detalle de compromisos

> **Estado (Decidido):** mientras se averigua la fuente, la pestaña se crea vacía con R12. Las reglas R5 a R8 quedan documentadas para cuando se tenga la fuente.

**R5 – Origen.** `Detalle POA - PPO` / `Detalle PPO` tiene los registros de la base de ejecución presupuestal de la subcuenta. Evidencia: sus columnas son un subconjunto de las 44 de la base de la que salen las tablas dinámicas de los globales (`ITEM`, `ID SOLICITUD`, `TERCERO`, … `TOTAL COMPROMETIDO`) y cada archivo tiene un único valor de SUBCUENTA. Esa base **no** viene en los archivos cargados hoy: habría que agregar una entrada (¿la «Ejecución presupuestal» de la Etapa 4 o el `B2_PPT0_REVISADA` semanal?).

**R6 – Filtro.** SUBCUENTA = nombre de la subcuenta en la base, que no coincide con el nombre del archivo (`ANT (2)` → «AGENCIA NACIONAL DE TIERRAS (2)», `PDET` → «PROGRAMAS DE DESARROLLO CON ENFOQUE TERRITORIAL -PDET», `ACCIONES COMUNITARIAS…` → «… -ARN», `ADS` → «AMBIENTE Y DESARROLLO SOSTENIBLE»). Hace falta ese nombre en la configuración. El valor de POA-PPO de los registros tampoco coincide siempre con el nombre de la pestaña (`2022-2029` en REINCORPORACION frente a la pestaña `PPO 2022 - 2026`).

**R7 – Columnas.** Hay 4 estructuras:

| Estructura | Archivos | Columnas |
| --- | --- | --- |
| Común (24) | 17 archivos | ITEM, ID SOLICITUD, TERCERO, IDENTIFICACION, CONTRATO, AÑO CONTRATO, DDP (FIDUCOLDEX), CDP y Fecha CDP (FCP 2018 y 2019), RESOLUCION, SUBCUENTA, ORIGEN RECURSOS, DETALLE OTROS RECURSOS, POA-PPO, VIGENCIA RECURSOS, LÍNEA DE ACCIÓN, ACTIVIDAD, META, «Corresponde al 15 %…», TOTAL COMPROMETIDO - TOTAL CON CDP, TOTAL PAGADO, PENDIENTE POR PAGAR |
| Variante | ANT (2), BID PRESTAMO | La común, con `POA-PPO (2)` o `TOTAL COMPROMETIDO` |
| Sin SUBCUENTA (23) | HERENCIA COLOMBIA, ZEII CATATUMBO - CATASTRO | La común sin SUBCUENTA |
| Con CRP (26–27) | SUSTITUCION, VISION AMAZONIA | La común más CRP y Fecha CRP (2018 y/o 2019) |

**R8 – Totales y control.** Debajo de los registros: una fila de totales (`SUM` de TOTAL COMPROMETIDO, TOTAL PAGADO y PENDIENTE POR PAGAR) y una fila de control = total del detalle − suma de los totales de las pestañas de periodo (debe dar 0). La fórmula de control nombra celdas concretas de cada pestaña (`'PPO 2021'!AF24`, `'POA 2018'!K22*1000000`), distintas por subcuenta, y algunas restan ajustes escritos a mano. **Decidido:** la herramienta calcula ese control al generar el archivo y deja el resultado en el log (✓ si da 0, ✗ con la diferencia); la fórmula no queda en el archivo.

## 7. Reglas propuestas para el detalle de pagos

> **Estado (Decidido):** mientras se averigua la fuente, la pestaña se crea vacía con R12.

Solo 4 subcuentas tienen pestaña de pagos, con 3 estructuras:

| Subcuenta | Columnas | Control |
| --- | --- | --- |
| PDET | IDENTIFICACIÓN, TERCERO, FECHA DE PAGO, CONTRATO, VIGENCIA, CONCEPTO, VR. BRUTO | Total − TOTAL PAGADO del detalle de compromisos |
| SUSTITUCION | Las anteriores más CDP, MES, AÑO, VOUCHER, CRP, FECHA (13) | Igual |
| ADR | IDENTIFICACIÓN, TERCERO, FECHA DE PAGO, CONCEPTO, COMPROBANTE, CDP, VR. BRUTO | Igual |
| SERVICIO SOCIAL PARA LA PAZ (`DETALLE PAGOS `) | 13 columnas del Detalle de pago (Nombre Subfideicomiso Pago, TIPO DE PAGO, RECURSOS, AÑO/MES DE EJECUCION…) y una tabla dinámica al lado | Contra la pestaña de periodo y la tabla dinámica |

**R9 (pendiente):** filtrar el Detalle de pago acumulado (salida de la Etapa 4) por la subcuenta y copiar las columnas de la estructura de cada archivo. Hace falta confirmar la fuente (¿acumulado de todos los meses?) y el filtro (¿SUBFIDEICOMISO, Nombre Subfideicomiso Pago?).

## 7a. Pestañas sin fuente: se crean vacías (Decidido)

**R12 – Pestañas sin fuente.** Las pestañas que no salen de los archivos globales se crean en el archivo nuevo, vacías, mientras se averigua su fuente. Aplica tanto a las que tienen casi todas las subcuentas como a las propias de una sola:

| Pestaña | Subcuentas | Filas de encabezado que se conservan |
| --- | --- | --- |
| `Detalle POA - PPO` / `Detalle PPO` | 23 (todas menos AECID-ART COL-039-B y KFW FASE 2 Y 3) | 1 |
| `Detalle Pagos` | PDET, SUSTITUCION, ADR, SERVICIO SOCIAL PARA LA PAZ (`DETALLE PAGOS`) | 1 |
| `Ejecución x Resolución` | SUSTITUCION | 2 |
| `Otros Recursos` | SUSTITUCION | 1 |
| `RENDIMIENTOS` | SERVICIO SOCIAL PARA LA PAZ | 2 |
| `Variacion Disponible` | SERVICIO SOCIAL PARA LA PAZ | 1 |

- **Qué es «vacía»:** solo las filas de encabezado, con su formato y los anchos de columna; sin filas de datos, totales, filas de control ni tablas dinámicas (como la de `DETALLE PAGOS` de SERVICIO SOCIAL PARA LA PAZ). Los encabezados de cada estructura se declaran en `config.py`, tomados del ejemplo de octubre (son las filas anteriores a la primera fila con un número o una fecha).
- **Qué pestañas lleva cada subcuenta y en qué orden:** las de su entrada en `config.py`. Una pestaña propia nueva se agrega ahí.
- **Nombre:** el de la configuración, con las correcciones de R10 (`Dealle POA - PPO` → `Detalle POA - PPO`, sin espacios sobrantes).
- **Log:** cada pestaña creada vacía queda en el log («creada vacía: sin fuente») para que el usuario la complete a mano.
- La pestaña de periodo PRIMERA INFANCIA – POA 2020, que no tiene origen en los globales, también se crea vacía (R11).
- Pendiente de revisar: `Otros Recursos` y `RENDIMIENTOS` tienen rótulos fijos en la primera columna (tipos de recurso, meses); con esta regla esos rótulos se pierden.

## 8. Por qué pesan los archivos y qué conviene al generarlos

| Causa | Archivos | Efecto |
| --- | --- | --- |
| Formato aplicado a millones de celdas vacías del detalle | REINCORPORACION (18,6 millones de celdas, 281 MB descomprimido), NIÑEZ Y ADOLESCENCIA (2,3 millones), ADR (1,5 millones), IMPLEMENTACION (1 millón), TEJIENDO PAZ, ANT (2), SERVICIO SOCIAL | Un archivo de 45 MB con 1.280 registros |
| Pestañas de 2018 con 16.000 columnas con formato | PDET, IMPLEMENTACION (y los globales) | Rango usado hasta la columna XFD |
| `styles.xml` de 12 MB (miles de estilos repetidos) | BID PRESTAMO, ADR, SERVICIO SOCIAL | Lentitud al abrir |
| Caché de tabla dinámica de una pestaña borrada (`BASE`, 22 MB) | Globales 2019 a 2022-2030 | Peso sin datos visibles |
| Detalle de pagos legítimamente grande (60.000 y 51.000 filas) | PDET, SUSTITUCION | Esperado |

Para la herramienta:

- **Lectura:** usar la lectura rápida (calamine) para los valores, recortando filas y columnas vacías al final; con openpyxl, cargar solo las pestañas necesarias y nunca recorrer el rango usado declarado (puede ser 1.048.576 × 16.384).
- **Escritura:** al generar, aplicar formato solo a las celdas con datos. Los archivos nuevos pesarán mucho menos que los actuales (estimado: menos de 1 MB salvo PDET y SUSTITUCION) y no tendrán vínculos externos.

## 9. Decisiones y preguntas abiertas

| # | Tema | Respuesta (9 de diciembre de 2026) |
| --- | --- | --- |
| 1 | Fórmulas de las pestañas de periodo | Solo valores (R3) |
| 2 | «Elaboró» | Lo escribe el usuario al procesar (parámetro) |
| 3 | Celdas fuera de la tabla | Las sumas sueltas no se copian (R2a); los totales y filas propios del archivo de la subcuenta tampoco: el bloque de totales se toma del global |
| 4 | Centavos negativos | Se llevan a 0 |
| 5 | Pestañas sin origen en los globales | Se crean vacías, para recordar que hay que conseguir su fuente (R11) |
| 6 | Diferencias entre la subcuenta y el global | El global es la fuente de verdad |
| 7 | Lista de subcuentas | Las 25 del ejemplo; puede haber más: agregar una subcuenta debe ser solo agregar su entrada en `config.py` |
| 8 | Nombres | Esquema del ejemplo, fecha unificada y sin errores de digitación (R10) |
| 9 | Origen del detalle de compromisos | Fuente desconocida por ahora: la pestaña se crea vacía (R12). Cuando se conozca, el nombre de SUBCUENTA y las columnas se toman de la configuración (declarados a partir del ejemplo de octubre) |
| 10 | Control del detalle | En el log, no en el archivo (R8) |
| 11 | Detalle de pagos | Fuente pendiente: la pestaña se crea vacía (R12) |
| 12 | Pestañas propias (`Ejecución x Resolución`, `RENDIMIENTOS`…) | Fuente pendiente: se crean vacías (R12) |

**Pregunta 3 – Celdas fuera de la tabla.** Al lado o debajo de la tabla de cada pestaña hay celdas sueltas que no forman parte del informe: sumas de comprobación que alguien escribió para cuadrar cifras (por ejemplo, un total a la derecha de la fila de TOTAL). Hay de dos tipos:

- *Sumas sueltas a la derecha*: en el global hay una cifra en una celda (como AG18 de BID PRESTAMO 2021) que en la subcuenta no está, o al revés (AV24 de PDET 2022-2025 solo está en la subcuenta). Pregunta: ¿se copian las del global (lo más simple, porque se copia la pestaña entera) o se borran?
- *Bloque «TOTAL RECURSOS APROPIACIÓN» debajo de la tabla*: en algunas subcuentas tiene filas que el global no tiene («TRASLADOS PPO 2022», «LIBERACION DE RECURSOS»…). Con la decisión 6, se toma el del global y esas filas se pierden. Pregunta: ¿es correcto?

**Decidido:** las sumas sueltas no se copian (R2a). Los totales y filas que solo están en el archivo de la subcuenta no se copian: el bloque se toma del global.

**Pregunta 9 – De dónde salen los registros de `Detalle POA - PPO`.** Esa pestaña es la lista de contratos y compromisos de la subcuenta (ITEM, TERCERO, CONTRATO, … TOTAL COMPROMETIDO, TOTAL PAGADO, PENDIENTE POR PAGAR). No sale de los 5 archivos globales, así que la herramienta necesita otro archivo de entrada. Hay que saber:

1. **Pendiente:** ¿de qué archivo copian hoy esas filas? Candidatos: la «Ejecución presupuestal» que ya se carga como opcional en la Etapa 4, o la base semanal `B2_PPT0_REVISADA <fecha>.xlsx`, a la que apuntan los globales.
2. ¿Cómo se filtra? Por la columna SUBCUENTA del archivo, pero el nombre allí no es el del archivo (`PDET` → «PROGRAMAS DE DESARROLLO CON ENFOQUE TERRITORIAL -PDET»). **Decidido:** declarar ese nombre en la configuración, tomado del `Detalle` del ejemplo de octubre (para los 2 que no tienen la columna SUBCUENTA, averiguarlo).
3. ¿Qué columnas? Hay 4 variantes (con o sin SUBCUENTA, con CRP). **Decidido:** conservar las columnas que tiene el `Detalle` de cada subcuenta en el ejemplo de octubre, declaradas en la configuración.

## 10. Impacto en la herramienta

| Necesidad | Estado actual | Cambio |
| --- | --- | --- |
| Leer varias pestañas de un archivo | El lector lee una hoja por archivo | Lectura de todas las pestañas (o de las indicadas) de cada archivo global |
| Copiar una pestaña con su formato | El escritor arma tablas con encabezado en la fila 1 | Copia de celdas con estilos, celdas combinadas, anchos y altos (openpyxl, celda por celda, solo el área usada) |
| Varios archivos de salida | Un archivo de salida por etapa | Salida en ZIP con un archivo por subcuenta y un solo log |
| Configuración | — | En `config.py`: por subcuenta, el archivo, las pestañas de periodo (pestaña de subcuenta → periodo y pestaña global), el nombre de SUBCUENTA en la base, la estructura del detalle y si tiene detalle de pagos |
| Parámetros | La etapa no tiene | `prepared_by` («Elaboró») y la fecha de corte (o deducirla del nombre de los globales) |
| Entradas nuevas | — | Ninguna por ahora. Cuando se conozcan las fuentes: base de ejecución presupuestal y Detalle de pago |
| Archivos del mes anterior (`ppo_subaccounts`) | Campo obligatorio | **Ya no se necesitan:** todo lo que aportaban (lista, orden y nombres de pestañas, encabezados de las pestañas vacías) queda en la configuración. Propuesta: quitar el campo; el usuario carga solo los 5 globales |

**Orden de implementación:** (1) pestañas de periodo (R1–R4, R2a, R10, R11) y pestañas vacías (R12), solo con los 5 archivos globales y la configuración; (2) detalle de compromisos (R5–R8) y (3) detalle de pagos (R9), cuando se conozcan sus fuentes. Cada paso con su caso histórico (`tests/cases/stage_05/2026-10/`).
