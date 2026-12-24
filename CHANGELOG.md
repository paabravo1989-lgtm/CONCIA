# ESM Trazabilidad · v2.1.2 hotfix

## Correcciones incluidas
- SE16N ahora se lee mediante streaming XML con lxml y sólo conserva las columnas utilizadas por R1–R3; se evita cargar el Excel completo de 42 columnas en pandas.
- Se agregan mensajes de avance cada 50,000 filas al registro del servidor.
- R1–R3 publican su hoja `Cadena por pedido` en la salida canónica `data/AAAA-MM/output/Resultado_Trazabilidad_ESM.xlsx`, que es el archivo que consulta el tablero.
- Se crea `processed.json` al terminar R1–R3 para que el tablero reconozca el resultado vigente.
- El tablero informa expresamente que sólo R1–R3 están procesados; R4–R7 no se marcan como conciliados por tener tablas vacías.
- Se conserva también el reporte específico `Resultado_Operativo_R1_R3_AAAA-MM.xlsx`.

## Dependencia adicional
- `lxml>=5.0` para acelerar el análisis XML de SE16N. Si no está disponible, el lector utiliza fallback de openpyxl en modo read-only.

## Validación
- `py_compile` correcto para `esm_app.py` y `esm_trazabilidad.py`.
- Se comprobó la estructura XML del SE16N compartido: 321,566 filas, 42 columnas, hoja `Sheet1`.
- La ejecución integral con el SE16N completo no pudo concluirse en este entorno de prueba; validar el tiempo final en el equipo Windows antes de producción.


## v3.3.1 · Publicación integral R1-R7
- Corregida la condición de publicación del resumen para leer resultados independientes R4-R7.
- Recuperados los contadores de R5 (6,742), R6 (710) y R7 (269).
- Actualizado el manifiesto de etapas procesadas y el libro consolidado.
- Añadido resumen ejecutivo y limitaciones de evidencia.

## V3.4 - 2026-12-24
- Selección múltiple de archivos por fuente desde el tablero.
- Conservación de originales en input/_archived por tipo de reporte.
- Consolidación por filas de archivos XLSX/XLSM con estructura de columnas compatible.
- Conteo de archivos acumulados por fuente y orientación explícita para cortes de fechas.
- La meta de 100% se define como cobertura y clasificación completa; no se fuerza el estado conciliado.


## V4.0 - 2026-12-24
- Centro de conciliación actualizado visualmente.
- Carga idempotente con SHA-256 por fuente y período.
- Rechazo de cargas repetidas y consolidación exacta de filas duplicadas.
- Manifiesto de carga ampliado con conteos de filas y huellas digitales.
- Protección contra consolidación de columnas incompatibles.
