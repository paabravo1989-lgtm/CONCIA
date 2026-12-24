# PROYECTO ESM · v2.1.2

1. Descomprime el ZIP completo en una carpeta nueva. Conserva una copia de la versión anterior y de `data/`.
2. Ejecuta `Ejecutar_ESM.bat`.
3. Selecciona el período y carga SE16N, MB51 y VL06O en Operación SAP R1–R3.
4. Valida los tres archivos y pulsa **Procesar etapa seleccionada**.
5. Durante SE16N, la ventana del servidor mostrará avances cada 50,000 filas. No cierres esa ventana.
6. Al terminar, el tablero debe mostrar el número de pedidos procesados y los estados de R1, R2 y R3. El reporte estará en `data/AAAA-MM/output/Resultado_Operativo_R1_R3_AAAA-MM.xlsx` y en la salida canónica `Resultado_Trazabilidad_ESM.xlsx`.

## Importante
- Esta versión corrige la publicación de resultados de R1–R3 y la lectura pesada de SE16N.
- R4 tiene un procesador independiente en esta versión; R5, R6 y R7 aún no deben considerarse implementados de extremo a extremo.
- Los valores de R4–R7 que aparezcan vacíos significan **no procesados**, no conciliados ni 100% correctos.
- No sobrescribas la carpeta de datos de producción sin respaldo.


## Recuperación e integración R5–R7 (21-12-2026)
- R5: procesa FacturasConceptos y genera candidatos por folio/referencia SAP. No declara UUID confirmado; exige validar importe/RFC y relación documental. Salida: `data/<period>/output/Resultado_R5_Factura_CFDI_<period>.xlsx`.
- R6: procesa complementos SAT vigentes/cancelados. El reporte resumido no contiene `DoctoRelacionado`, por lo que conserva los 710 registros como pendientes de relación UUID; no inventa factura pagada. Salida `Resultado_R6_Complementos_<period>.xlsx`.
- R7: reutiliza el expediente previo de compensaciones DZ–RV por `Doc.compensación`. Salida `Resultado_R7_Compensacion_<period>.xlsx`; conserva estado de cuadre, diferencia y pendiente de dictamen.
- Los resultados R5/R6/R7 se publican en el tablero y en los endpoints de bloques de etapa.
- R7 es conciliación contable DZ–RV; el vínculo complemento SAT↔DZ sigue pendiente de evidencia fiscal/aplicación.


## Integración final de resultados (21-12-2026)
- El tablero carga R1-R3 desde el resultado operativo y R4, R5, R6 y R7 desde sus libros independientes.
- `/api/overview` ahora habilita los siete bloques cuando existe su metadato y su archivo de salida; evita mostrar 0 registros por ignorar las etapas independientes.
- R5: 6,742 CFDI; 5 probables y 6,737 por revisar. Ningún UUID se declara confirmado por una simple coincidencia de referencia.
- R6: 710 complementos; 709 vigentes; 710 pendientes del detalle `DoctoRelacionado`.
- R7: 269 grupos; 138 con cuadre DZ-RV, 22 con diferencia y 109 sin RV identificado.
- El Excel consolidado se actualizó con las hojas de resultados R4-R7 y un Resumen ejecutivo.
- El universo de tarjetas suma 155,680 filas (R1, R2 y R3 contabilizan cada pedido en su propia relación); pendientes 15,633 y probables 17. No interpretar esa suma como documentos únicos.
