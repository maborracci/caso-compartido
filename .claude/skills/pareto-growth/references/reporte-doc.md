# Reporte para Dirección (Claude Docs): qué se actualiza en cada corte

Doc "Análisis Pareto de cuentas: Reporte para Dirección": https://claude.ai/artifact/FcMermddqB2HmBMXez4uTF (doc id 764fb36d-27b8-487a-b080-cb3f799cffea).

Antes de tocar el doc, cargá la guía del conector de docs. Primero `guide` con topic.index, después topic.editing, y en otra llamada topic.charts. Leé el outline de las dos pestañas.

Mantené la estructura, las secciones y la redacción del corte anterior. Cambiá solo cifras, fechas y nombres por los del JSON nuevo. Usá reemplazos guardados (ifHash/ifRev) o por find.

## Pestaña principal (archivo 3747f82b-7923, cuerpo 7cccbfbe-0d19)
- Título: "· Corte al dd/mm/aaaa". Fecha del byline: hoy.
- Párrafo "Corte…" y mensaje clave.
- Tabla de KPIs, del JSON: farmacias con trx, % farmacias, transacciones, % transacciones, trx por farmacia, importe neto y % importe neto.
- Sección "Frecuencia, no ticket": tabla de ticket promedio por grupo, con `ticket_bruto` (farmacias, transacciones con tarjeta y QR, importe bruto y ticket). También la frase con el rango de tickets de G1 a G5. Para la usuaria, que el ticket sea parecido en todos los grupos es un hallazgo central: no lo saques.
- Párrafos debajo de los gráficos, alerta de Sin trx, recomendaciones y captions.
- Notas:
  - fecha de los datos;
  - farmacias sin cruce (`ticket_bruto.sin_cruce`);
  - si el corte anterior es comparable, una línea "Respecto del corte anterior (al <fecha>): …" con la variación de transacciones, farmacias con trx y farmacias Sin trx.

Gráficos (widgets):

| Widget | Qué muestra | Filas | Textos que citan números |
|---|---|---|---|
| b47ad87e-d4f3 | Curva de Pareto por transacciones | grupo/slug/cuentas/trx | Título y aria-label: % de farmacias y de transacciones de G1+G2 |
| 14b66260-80cf | Transacciones por farmacia por grupo | grupo/slug/cuentas/trx | Título y aria-label: "Una farmacia de G1 hace N veces más transacciones que una de G5" |
| 2ff7c98d-c381 | Transacciones mensuales de Sin trx en el año | mes/slug/trx_mil (el último mes, parcial, con asterisco) | Título: el pico y el último mes completo |

Para cada widget:
1. `read` (engine widget) para ver el código.
2. draft-edit con las filas y los textos nuevos.
3. `read` con payload kind screenshot. Si el resultado queda en un archivo, sacá el PNG en base64 y miralo con Read.
4. Corregí los solapamientos de etiquetas y recién ahí publish.

## Pestaña "Reactivación Sin trx" (archivo 1091b896-8902, cuerpo a309fd35-144b)
- Lead con top20_transacciones, top20_pct y top100_pct.
- Olas con la cantidad de farmacias que quedan.
- Tabla con los 20 de `sin_trx.top20` (provincia, transacciones, importe neto).
- Párrafo final con:
  - la fecha de corte;
  - qué farmacias entran y salen del top 20 respecto del corte anterior;
  - el nombre del Excel nuevo, con la mención de la hoja "Prioridad de contacto".

## PDFs
- Exportá cada pestaña con `export` del conector de docs (format pdf, paper a4).
- Si el resultado queda en un archivo, pasalo por `scripts\guardar_pdf_export.ps1 -JsonPath <archivo> -OutFile <pdf>`.
- El PDF principal tiene que tener 3 imágenes (los gráficos). Si tiene menos, volvé a exportarlo.
