# Etapa 5 – Ejecución de los PPO

Objetivo: generar los archivos con la información de la ejecución de los PPO.

**Estado actual:** se cargan en un solo campo los 5 archivos de la ejecución global y se reconoce el periodo de cada uno por su nombre. Solo se verifica que cada archivo abra como `.xlsx`. La etapa todavía no tiene reglas y no genera datos.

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

Por especificar: nombres de las pestañas (o cómo reconocer las subcuentas), fila de encabezados y columnas obligatorias de cada pestaña, y si la estructura es la misma en todos los periodos.

## Reglas aplicadas

Por especificar. Las reglas propias de la etapa usarán la serie 50x (`LIM-501`, `VAL-501`, `TRA-501`, …).

## Archivo de salida

Por especificar: estructura, formato y nombre de los archivos con la información de la ejecución de los PPO.

## Tareas manuales del usuario

Por especificar.
