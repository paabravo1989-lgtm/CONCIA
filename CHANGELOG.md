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


## V5.0.0 · Carga acumulativa e incremental (2026-12-28)

- La carga de nuevas versiones XLSX/XLSM integra columnas nuevas mediante unión de esquema.
- La consolidación mantiene el nombre de hoja que consumen los motores; para CFDI conserva `Facturas` y encabezados en la tercera fila.
- Los originales se conservan individualmente en `input/_archived/<FUENTE>/`; SHA-256 impide duplicados exactos.
- Índice global `data/_global/uploads_index.json` para identificar periodos con evidencia.
- Endpoint `GET /api/diagnostico?period=AAAA-MM` con faltantes, etapas desactualizadas y recomendaciones de reportes/campos.
- El Centro incorpora el botón **Qué falta**.
- Las cargas marcan etapas dependientes como desactualizadas sin borrar resultados previos.
- El motor conserva caché por fuente (tamaño y fecha de modificación) e invalida sólo la fuente modificada.
- La conciliación automática procesa sólo etapas nuevas o desactualizadas que tengan los archivos requeridos.
- Se agrega `import time` para los reintentos de publicación en Windows.

### Validación
- `py_compile` correcto para todos los módulos Python.
- Suite existente: **11 pruebas aprobadas**.
- Se probaron en memoria la unión de columnas distintas y la conservación de la hoja/encabezado de CFDI.
- No se ejecutó una conciliación integral con los datos reales en este entorno.

### Alcance interperiodo
El índice global identifica los meses que contienen archivos y conserva cada periodo separado. Esta versión no declara automáticamente conciliaciones entre meses distintos; el cruce documental interperiodo debe validarse con llaves como UUID, RFC, sociedad, documento SAP, moneda y fecha para evitar falsos positivos.

## 5.1.0 — Carga de estados de cuenta PDF
- Nuevo módulo de carga PDF independiente del catálogo Excel.
- Conserva el PDF original por periodo y detecta duplicados SHA-256.
- Extrae texto por página y detecta renglones candidatos con fecha e importe.
- Marca R7 como desactualizado sin borrar resultados anteriores.
- La extracción es preliminar: no confirma conciliaciones ni reemplaza el cruce con FBL5N/DZ/CFDI.
- PDF escaneado sin capa de texto se identifica como caso que requiere OCR.


## V5.3.1 · Corrección de ejecución posterior a la carga
- La carga de PDF ahora encola R7 después de guardar y extraer el estado de cuenta.
- R7 incorpora una hoja `Banco PDF - evidencia` con movimientos candidatos extraídos y métricas de archivos/líneas.
- Los candidatos bancarios permanecen pendientes: no se declaran conciliados por importe o texto sin una llave verificable contra DZ/RV.
- El ZIP de XML ya se procesa en el endpoint de servidor; la interfaz ya no solicita un segundo reprocesamiento redundante.
