# Herramienta de consolidación FCP

Herramienta que automatiza parte del proceso de consolidación del informe de ejecución presupuestal y financiera del FCP. Procesa, por etapas, los archivos de Excel del proceso; por ahora cubre las tres primeras etapas (ver [Qué hace la herramienta](#qué-hace-la-herramienta)).

En cada etapa usted carga los archivos y la herramienta:

1. Revisa que tengan la estructura esperada.
2. Aplica automáticamente las tareas definidas para esa etapa (limpieza, eliminación de duplicados y validaciones, incluido el cruce con otros reportes, como los informes de Tesorería o el AP Voucher).
3. Le entrega un **archivo procesado** y un **archivo de log** con todos los cambios y hallazgos, para que haga las revisiones y correcciones manuales antes de continuar con la siguiente etapa.

Sus archivos originales **nunca se modifican**. Todo se ejecuta en su equipo: no se envía información a internet.

---

## Qué hace la herramienta

El proceso de consolidación tiene más etapas y pasos de los que hoy cubre la herramienta. Por ahora, la herramienta automatiza las **cuatro primeras etapas**; las demás se siguen haciendo manualmente y se irán agregando a medida que se definan sus reglas. Dentro de cada etapa, la herramienta aplica los pasos que ya están definidos; las tareas que aún no están automatizadas siguen a cargo del usuario.

Las etapas se hacen en orden. El archivo procesado de una etapa es el que se carga en la siguiente.

| Etapa | Archivos que se cargan | Resultado |
| --- | --- | --- |
| 1. Limpieza del reporte ETY | Reporte ETY de pagos | Reporte limpio, sin duplicados y con la columna Diferencia (`..._E01_procesado.xlsx`) |
| 2. Conciliación de pagos | Reporte de la Etapa 1 y un informe de pago de Tesorería por cada fecha de pago | Reporte con los comprobantes que no están en Tesorería señalados (`..._E02_procesado.xlsx`) |
| 3. Cruce con el AP Voucher | Reporte de la Etapa 2 y el AP Voucher | Reporte con los comprobantes cerrados o cancelados señalados (`..._E03_procesado.xlsx`) |
| 4. Integración al Detalle de pago | Reporte de la Etapa 3 | Archivo con la estructura y el formato del Detalle de pago y los datos del ETY (`..._E04_procesado.xlsx`) |

En todas las etapas, lo primero es revisar la estructura de cada archivo (hoja, encabezados, columnas y su orden). Si algo no corresponde, la herramienta se detiene sin generar resultados y explica qué falta y dónde. Cada etapa también guarda un **log** en Excel con todo lo que se hizo.

### Etapa 1 – Limpieza del reporte ETY

Se carga **un** reporte ETY de pagos (24 columnas, encabezados en la fila 4). La herramienta:

1. Quita las tres filas de título del reporte.
2. Convierte a moneda VR. BRUTO, VR. RTEFTE, VR. RETEIVA, VR. RETEICA, VR. TASAS e Importe.
3. Elimina las filas de «Distribución Caja».
4. Agrega la columna **Diferencia** (VR. BRUTO menos retenciones, tasas e Importe), como fórmula de Excel.
5. Ordena por Comprobante.
6. Entre los registros con Diferencia 0, elimina:
   - los comprobantes que tienen VR. BRUTO en 0 en todos sus registros;
   - los duplicados del mismo Comprobante que son iguales o que solo difieren en Dpto, Cd Fnd o Producto (se conserva el primero). Si difieren en Subfideicomiso, Cuenta, Programa u otra columna, se conservan todos.
7. Señala en amarillo los comprobantes que siguen repetidos, para revisarlos.
8. Señala en rojo la celda de **Cuenta** si no corresponde a su Subfideicomiso o si falta alguno de los dos, para corregirlo.

### Etapa 2 – Conciliación de pagos

Se carga el reporte procesado en la Etapa 1. Al cargarlo, aparece un campo por cada fecha de pago del reporte (columna FECHA DE PAGO) para cargar el **informe de pago de Tesorería** de esa fecha. Todos son obligatorios.

Cada informe se revisa apenas se carga, y debajo de su campo aparece el resultado:

1. Se usan solo los pagos de la hoja Pagos con UN **AP656**.
2. Se verifica que su F Ejec sea la fecha del campo donde se cargó. Si no lo es, casi siempre es porque el informe se cargó en el campo de otra fecha, y no se puede procesar.
3. Si un Comprobante se repite en el informe, se cuenta una sola vez.
4. Se calcula el total de Impt Bruto y se compara con el total de VR. BRUTO del reporte ETY de esa fecha. Si son iguales, el resultado aparece en **verde**; si no, en **rojo**, con la diferencia.
5. Se buscan los comprobantes del reporte ETY de esa fecha que no están en el informe. Si falta alguno, el resultado aparece en rojo y los lista.

Una diferencia en los totales o un comprobante que falta no impiden procesar. Al procesar, cada comprobante que falta queda señalado como Error (en rojo) en el archivo procesado. Después de conciliar, se eliminan del reporte ETY los registros sin Programa cuyo Más Info contiene «REN-RENDIMIENTOS», «Pago de ReteICA», «rendimientos bancarios», «RETEICA», «Retefuente» o «Estampillas» (los informes de pago también traen esos pagos, por eso se eliminan hasta aquí). Los informes de Tesorería no se modifican ni hacen parte del archivo procesado.

Si corrige el reporte ETY y lo vuelve a cargar, los informes de las fechas que siguen en el reporte se conservan y se revisan de nuevo, sin cargarlos otra vez.

### Etapa 3 – Cruce con el AP Voucher

Se cargan el reporte procesado en la Etapa 2 y el **AP Voucher** (reporte «Información Revisión Voucher»). Al presionar Procesar, la herramienta busca en el reporte ETY los comprobantes que en el AP Voucher están:

- **Cerrados** (Estado Cierre «Cerrado»): se resaltan en **naranja claro**.
- **Cancelados** (Acción «Cancelado»): se resaltan en **gris claro**.

Al terminar, una notificación lista los comprobantes encontrados de cada caso. El reporte ETY no cambia: solo se resaltan esos comprobantes, para revisarlos manualmente. El AP Voucher no se modifica.

### Etapa 4 – Integración al Detalle de pago

Se carga el reporte procesado en la Etapa 3. Al presionar Procesar, la herramienta genera un archivo con las columnas, encabezados, anchos y formatos del **Detalle de pago**, para importarlo manualmente a ese archivo. Debajo de los encabezados se copian, fila por fila y sin cambios, Identificación, Tercero Principal, FECHA DE PAGO, los valores (VR. BRUTO a VR. TASAS), Importe (como VR_NETO), Asiento, Comprobante (con el prefijo «656-»), Nº Sec Doc, Más Info (como CONCEPTO), Subfideicomiso, Cuenta y Programa, con el formato de fecha y moneda del Detalle de pago. Se asignan los valores fijos de todos los registros (FIDUPREVISORA, GL 656, Q_PAGOS 1, AMORTIZACION_ANTICIPO y MULTA en 0) y, en RANGO, el año en que se genera el archivo. TIPO_DE_PAGO y NO_BENEFICIARIOS salen de CONCEPTO: si contiene BENEF_<número>_ con más de 1 beneficiario, MASIVO y ese número; si no (o con BENEF_1_), INDIVIDUAL y 1. NOMBRE_SUBFIDEICOMISO_PAGO, RECURSOS y FUENTE_DE_RECURSOS (PGN u OTROS) se asignan según el Subfideicomiso. VALIDACION se calcula con la misma fórmula de Diferencia y CONTRATO con la fórmula del Detalle de pago, que toma el número de contrato de CONCEPTO. Si el CONTRATO es un número, VIGENCIA se toma de CONCEPTO (por ejemplo, CONTRATO_1345-2025 → 2025), y CONTRATO_2 une CONTRATO y VIGENCIA con la fórmula del Detalle de pago. Las demás columnas quedan vacías por ahora.

**PAC vigente:** debajo del cargador hay un campo «PAC vigente» (por ejemplo, PAC JULIO 2026). Es el valor de RECURSOS para los Subfideicomisos del PAC y los Programas 0001 y 0002. Cuando cambie el PAC, escriba el nuevo (por ejemplo, PAC NOVIEMBRE 2026) antes de procesar: la herramienta lo recuerda y lo propone la próxima vez (lo guarda en el archivo `parametros.json` de su carpeta). El valor usado queda en el log de ejecución.

**Ejecución presupuestal (opcional):** debajo del reporte ETY puede cargar la Ejecución presupuestal. Si la carga, se revisa de inmediato que tenga las columnas del archivo de referencia; si no, aparece el error y no se puede procesar. Al procesar, por cada contrato del ETY se buscan en ella los registros del mismo número de contrato y vigencia con saldo pendiente por pagar mayor que 0, y en la columna nueva FUENTES_EJECUCION_PRESUPUESTAL, a la derecha, se escriben los nombres de sus fuentes de recursos, sin repetir y separados por coma (por ejemplo, «PGN, FONDO PAZ (CONVENIO 736-2022)»), aunque haya un solo registro. La fuente CLAUSULAS DE APREMIO se incluye siempre, aunque su saldo pendiente sea 0. El log de ejecución lista los contratos con más de una fuente, para revisarlos. Si no la carga, el archivo se genera igual, sin esa columna.

**Entradas contables (opcional):** también puede cargar las entradas contables del módulo GL (por ejemplo, «ENTRADAS_CONTABLES_GL_CONTB-39063351.xlsx»). No importa en qué fila estén los encabezados: la herramienta los busca y omite las filas de título de arriba. Solo se revisa que tenga las columnas Ref y Descripción Cuenta Alternativa; si le falta alguna, aparece el error y no se puede procesar. Al procesar, los registros cuyo comprobante aparece en Ref en una entrada con la descripción «MULTAS Y MORA» se marcan con ese texto en la columna nueva MULTAS_ENTRADAS_CONTABLES, a la derecha de todas, y el log de ejecución los lista para revisarlos. Si no la carga, el archivo se genera igual, sin esa columna.

**Número de la semana:** debajo del PAC vigente hay un campo «Número de la semana (INFORME_SEMANAL)». Escriba el número de la semana del informe (por ejemplo, 1010 o 0010): se escribe tal cual, con sus ceros, en la columna INFORME_SEMANAL de todos los registros. Es obligatorio cada vez que procesa: la herramienta no lo recuerda, así que el campo aparece vacío y Procesar no se habilita hasta que lo escriba.

### Etapa 5 – Ejecución de los PPO

Genera los archivos de las subcuentas con la ejecución de sus PPO. En el campo «Ejecución global de los PPO» se cargan, todos a la vez o uno por uno, los 5 archivos de la ejecución global: 2018, 2019, 2020, 2021 y 2022-2030. La herramienta reconoce cada uno por su nombre, que debe contener «POA» o «PPO» seguido del periodo (por ejemplo, «Ejecución POA 2018 - NOVIEMBRE-30-26.xlsx» o «Ejecución PPO 2022 - 2030 - NOVIEMBRE-30-26.xlsx»), y todos deben tener la misma fecha de corte al final del nombre. Debajo del campo, una tabla muestra qué archivo corresponde a cada periodo y cuáles faltan. En el campo «B2 presupuesto revisado» se carga el archivo B2 (por ejemplo «B2_PPT0_REVISADA Oct-31-26.xlsx»), de cuya pestaña BASE sale el detalle de compromisos. Escriba en «Elaboró» su nombre y pulse Procesar (tarda cerca de un minuto). Se descarga un ZIP con un archivo por subcuenta: cada pestaña de periodo es la copia de la pestaña del archivo global, con la fecha de reporte y el nombre de quien elabora actualizados; el detalle de compromisos tiene los registros de la subcuenta en la pestaña BASE del B2, con las columnas, los colores y el formato de los detalles de octubre y la fila TOTAL; las pestañas que aún no tienen fuente (por ejemplo, el detalle de pagos) quedan vacías, solo con sus encabezados, para completarlas a mano. La notificación al terminar las lista.

---

## Instalación (solo la primera vez)

La herramienta usa un programa llamado **uv**, que se encarga de instalar todo lo demás (Python y las librerías). Solo hay que instalarlo una vez.

### Windows

1. Abra el menú Inicio, escriba **PowerShell** y ábralo.
2. Copie y pegue este comando y presione Enter:

   ```
   powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
   ```

3. Cuando termine, cierre la ventana de PowerShell.

### macOS

1. Abra la aplicación **Terminal** (búsquela con Cmd + Espacio).
2. Copie y pegue este comando y presione Enter:

   ```
   curl -LsSf https://astral.sh/uv/install.sh | sh
   ```

3. Cuando termine, cierre la ventana de Terminal.

---

## Uso

1. Abra la carpeta de la herramienta.
2. Haga doble clic en:
   - **Windows:** `start_windows.bat`
   - **macOS:** `start_mac.command` (la primera vez, si macOS lo bloquea: clic derecho > **Abrir** > **Abrir**).
3. La primera vez tarda unos minutos mientras se instalan los componentes. Luego se abre la herramienta en su navegador.
4. En la barra lateral, elija la **etapa**.
5. Cargue los archivos que pide la etapa y presione **Procesar**.
6. Revise el log de ejecución y las acciones realizadas, y descargue el **archivo procesado** y el **log**.
7. Haga las correcciones manuales que indica el log y continúe con la siguiente etapa.

Para cerrar la herramienta, cierre la ventana negra (consola) que se abrió al iniciarla.

### Dónde quedan los archivos

Los archivos procesados y los logs quedan donde su navegador guarda las descargas (normalmente, la carpeta **Descargas**). La herramienta no guarda otra copia: descárguelos antes de presionar «Nuevo procesamiento» o de cerrarla. Si pierde alguno, cargue los mismos archivos y procese de nuevo: el resultado es el mismo.

### Cómo leer el log

Mientras procesa, la herramienta muestra en pantalla cada paso que va haciendo y su resultado (por ejemplo, «Eliminando las filas de título del reporte → 3 filas eliminadas: filas 1, 2 y 3»). Si el proceso se detiene, ahí se ve en qué paso y por qué.

Al terminar, los resultados se organizan en dos pestañas: **Log de ejecución** (los pasos) y **Acciones realizadas**: todo lo que la herramienta hizo, una fila por acción (fila eliminada, valor modificado, hallazgo, columna agregada…), en el mismo orden en que se hizo.

El log es un archivo de Excel con tres hojas:

- **Ejecución:** los mismos pasos que se vieron en pantalla, con su resultado.
- **Acciones:** la misma tabla de acciones realizadas que se vio en pantalla: cada registro eliminado y su motivo, cada valor modificado, cada hallazgo y cada columna agregada. Los hallazgos de severidad **Error** deben corregirse antes de la siguiente etapa; las **Advertencias** deben revisarse.
- **Reglas:** las reglas que aplica la etapa, en orden, con el código que aparece en la hoja Acciones.

La columna **Fila** indica la fila en su archivo original, para que pueda ubicarla fácilmente en Excel.

En el archivo procesado, las celdas con hallazgos quedan resaltadas: **rojo** para los errores, **amarillo claro** para las advertencias y, en la Etapa 3, **naranja claro** (comprobantes cerrados) y **gris claro** (comprobantes cancelados).

### Si algo sale mal

- Si la herramienta indica que un archivo no tiene la estructura esperada, el mensaje dice qué archivo y qué falta. Corríjalo y vuelva a cargarlo.
- Si aparece un "error inesperado", envíe el archivo `errores.log` (está en la carpeta de la herramienta) a la persona que mantiene la herramienta.

---

## Para quien mantiene la herramienta

Ver `CLAUDE.md` (lineamientos de desarrollo). Comandos principales:

```
uv sync                       # Instalar el entorno
uv run streamlit run app.py   # Abrir la interfaz
uv run pytest                 # Ejecutar las pruebas
```

### Comparar los valores de dos archivos

`compare_files.py` compara dos archivos `.xlsx` (solo los valores, sin estilos) e indica la hoja y la celda de cada diferencia. Las muestra en pantalla y las guarda todas en `output/<nombre del nuevo>_diferencias.xlsx`. No modifica los archivos comparados.

```
uv run compare_files.py "ruta/original.xlsx" "ruta/nuevo.xlsx"
```

El script funciona solo: se puede copiar a cualquier carpeta (por ejemplo, Descargas) y ejecutar desde allí con el mismo comando, sin el resto de la herramienta. uv instala la primera vez las librerías que necesita. Debe ser `uv run compare_files.py`, sin `python`; con `python` fuera de la carpeta de la herramienta aparece el error «No module named 'python_calamine'». El detalle se guarda en una carpeta `output` junto al script.

Opciones:

- `--tolerance 0.01`: ignora las diferencias entre números de hasta ese valor.
- `--sheet "Nombre original=Nombre nuevo"`: compara dos hojas que tienen nombres distintos. Se puede repetir.
- `--by-position`: compara la fila 1 con la 1, la 2 con la 2, etc. Sin esta opción, una fila que falta o sobra se informa una vez y no descuadra las siguientes.
- `--max 500`: cantidad de diferencias que se muestran en pantalla (100 si no se indica).

Las columnas se comparan siempre por su posición: si se inserta una columna, las que siguen aparecen como distintas.

### Generar el paquete para distribuir

La herramienta se entrega como un archivo `.zip` con la carpeta completa. Se genera con `git archive`, que incluye **solo los archivos guardados en git**: deja fuera `output/`, `tests/cases/`, los `.xlsx` y `.venv/`, así que ningún dato real sale en el paquete. No comprima la carpeta a mano, porque arrastraría esos archivos.

Los comandos son los mismos en Windows (PowerShell) y en macOS (Terminal), desde la carpeta de la herramienta. En el ejemplo, la versión es `0.2.0`; cámbiela por la que corresponda.

1. Verifique que todas las pruebas pasen:

   ```
   uv run pytest
   ```

2. Cambie la versión en `pyproject.toml` (línea `version = "0.2.0"`) y, en `CHANGELOG.md`, cambie el título «Sin publicar» por `## 0.2.0`.

3. Guarde los cambios en git:

   ```
   git add pyproject.toml CHANGELOG.md
   git commit -m "chore: Release 0.2.0"
   ```

4. Genere el `.zip` con lo que está guardado en git (`HEAD` es el último commit):

   ```
   git archive --format=zip --prefix=fcp-consolidation/ -o fcp-consolidation-0.2.0.zip HEAD
   ```

   Los cambios que no estén en un commit **no entran en el paquete**. Antes de generarlo, verifique con `git status` que no quede nada pendiente (salvo la carpeta `.claude/`, que no hace parte de la herramienta).

   El archivo `fcp-consolidation-0.2.0.zip` queda en la carpeta de la herramienta (git no lo guarda, porque está en `.gitignore`). Al descomprimirlo se crea la carpeta `fcp-consolidation`.

5. Opcional: revise qué archivos contiene el paquete (no debe aparecer ningún `.xlsx` ni la carpeta `output/`):

   ```
   tar -tf fcp-consolidation-0.2.0.zip
   ```

Para actualizar, el usuario reemplaza la carpeta por la del `.zip` nuevo. Al abrir la herramienta, uv instala solo lo que haya cambiado.
