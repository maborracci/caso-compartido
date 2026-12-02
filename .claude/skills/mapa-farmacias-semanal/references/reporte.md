# Cómo actualizar el reporte publicado

Reporte: **https://claude.ai/artifact/1QyQDyhUKsZBovcyRKzRKB** (slug `0358dd5c-cdc1-4bc8-ba86-7c9900959b06`).
Es un artifact del tipo Data/Dashboard: el contenido vive en su base de datos, no en archivos. Se lee y se escribe con las herramientas `db_*` del servidor claude-artifacts (`db_list`, `db_get`, `db_write`, `db_str_replace`) y los CSV se suben con `upload_asset`. Si el artifact está compartido (`read` = users/org/public), cada escritura necesita `shared_live` con ese valor. Si es público, pedir antes el OK del usuario.

## 1. Subir los datos de la semana

Para cada CSV de la carpeta `informes\mapa-farmacias\datos\<corte>\`:

| dataset (doc `datasets/<id>`) | archivo |
|---|---|
| en_alta | en_alta.csv |
| sin_imei | sin_imei.csv |
| por_activar | por_activar.csv |
| en_uso | en_uso.csv |
| en_uso_resumen | en_uso_resumen.csv |
| sin_uso | sin_uso.csv |
| nuevas | nuevas.csv |
| digi_v1 | digi_v1.csv |
| altas_mes | altas_mes.csv |
| stock_inicial | stock_inicial.csv |
| tiempo_alta | tiempo_alta.csv (solo si cambió) |
| evolutivo_mensual | evolutivo_mensual.csv |
| evolutivo_semanal | evolutivo_semanal.csv |

1. `upload_asset` con todos los archivos (hasta 10 por llamada). Cada uno devuelve una url `/_blob/<id>`.
2. `db_list` de la colección `datasets` para leer la versión de cada documento.
3. Un solo `db_write` con un `update` por dataset (con `ifVersion`), cambiando `source.url`, `edit {at, via:'claude'}`, `updated {at, by:'claude'}` y la fecha en `description`. En `stock_inicial` también va el `title` «Stock semanal <ant> → <corte>».

**No escribir nunca en paralelo una operación que dependa de otra.** Por ejemplo, el `db_write` necesita la url que devuelve `upload_asset`.

## 2. Actualizar las fechas del texto de la página

La página es el documento `files/index.html` (campo `text`). Antes de editar, hacer un `update` con `edit {at, via:'claude'}` y su `ifVersion`. Después, un `db_str_replace` por cambio, encadenando `ifVersion`. Hay que buscar las fechas del corte anterior y reemplazarlas:

| Dónde | Texto (ejemplo al corte 24/11, contra 17/11) |
|---|---|
| Título del cuadro | `Stock por estado: 17/11 al 24/11` |
| Bajada del cuadro | `…entre la foto por farmacia del 17/11 y la del 24/11: …no estaba en él el 17/11, y sale si el 24/11 ya no está.` |
| Columnas | `Stock inicial 17/11` / `Stock final 24/11` |
| Nota del cuadro | `Comparación semanal: foto del 17/11 contra la del 24/11.` |
| Fuentes (arriba) | `datos actualizados al 24/11/2026 con Fecha de Alta hasta el 20/11/2026; y Excel de BHUB «cuentas sin IMEI» al 23/11/2026. Antigüedades calculadas al 24/11/2026 (Aprobadas, al 23/11).` |
| Tendencia | `…ingresos hasta el 20/11.` (y el mes, si cambió: «Noviembre lleva») |
| Ingresos 30 días | `Ver ingresos al onboarding de los últimos 30 días (25/10 al 20/11), en cualquier estado` |
| Supuestos | `con Fecha de Alta del 15/10/2024 al 20/11/2026.` y `Excel de BHUB al 23/11/2026` |
| Tiempo de alta (sección 2) | `…en noviembre (hasta el 16/11)…` solo si llegaron valores nuevos de Looker |

Si el usuario pidió cambios de texto o estructura en la conversación, hacerlos con el mismo mecanismo. La página sigue la regla de «un solo escritor»: los scripts escriben solo dentro de `dash.draw`; afuera, solo listeners y atributos.

## 3. Verificar

Abrir el reporte en Chrome y revisar:
- Que el cuadro de stock cierre: inicial + entradas − salidas = final.
- Las secciones 1 a 6.
- Que no aparezca «—» donde debería haber un número.

`db_get` de `data/users/<id de db_whoami>/check` devuelve los errores de la página, si los hubo.
