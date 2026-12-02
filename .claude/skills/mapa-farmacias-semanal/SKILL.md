---
name: mapa-farmacias-semanal
description: Actualización semanal del reporte «Mapa de Farmacias» de Farmapay (https://claude.ai/artifact/1QyQDyhUKsZBovcyRKzRKB). Pide los archivos de la semana (Excel de BHUB de cuentas sin IMEI, export del CRM Odoo, legajos observados), baja los listados de Power BI, arma los datos y la foto semanal, compara con la semana anterior (entradas y salidas por estado), publica el reporte y entrega las alertas de inconsistencias. Usala siempre que el usuario pida actualizar, correr o refrescar el mapa de farmacias, el reporte semanal, el embudo o funnel de farmacias, el stock por estado (Nuevas, En alta, Aprobadas sin IMEI, Por activar, En uso, Sin uso), o cuando adjunte un `cuentas_sin_imei_*.xlsx` o un export «CRM Odoo Leadoportunidad» para sumar al reporte, aunque no nombre la skill.
---

# Mapa de Farmacias: actualización semanal

El reporte muestra cada semana el stock de farmacias de Farmapay en seis estados, cada uno con su área responsable:

| Estado | Qué es | Owner | Fuente |
|---|---|---|---|
| Nuevas | CRM «Alta en proceso (1/2)» + «Alta en proceso (2/2)» no observadas | Comercial | Power BI · Export funnel |
| En alta | «Alta en proceso (2/2)» observadas + «Envío datos complementarios» | Compliance | Power BI · Export funnel |
| Aprobadas y pendientes de configuración | Cuenta PV activa en BHUB sin IMEI | Operaciones | Excel de BHUB |
| Por activar / En uso / Sin uso | Sin transacciones nunca / con transacciones en 30 días / operó y no en 30 días | Growth | Power BI · Export funnel |

El objetivo del negocio es que **todas las farmacias estén En uso**. Por eso el reporte pinta en verde lo que acerca a ese objetivo (sube En uso, bajan los demás estados) y en rojo lo que aleja.

Todo el trabajo queda en el repo `caso-compartido`. Rutas relativas a la raíz del repo:
- `informes\mapa-farmacias\datos\<corte>\`: datos de cada semana. Ahí van los CSV del reporte, `crm_lead.txt` y `extraccion\` con los listados de Power BI.
- `informes\mapa-farmacias\fotos\foto_<corte>.csv`: foto por farmacia, que es la base de entradas y salidas.
- `informes\mapa-farmacias\correcciones_crm.csv`: CUIT y droguería que el usuario corrigió a mano (nombre + subgrupo). Se aplica en cada corrida. El subgrupo puede ser una etapa de Nuevas o En alta («Anterior a firma», «Pendiente de firma», «Observado», «Envío datos complementarios») o un estado de Growth («Por activar», «En uso», «Sin uso»). Si el nombre lleva coma, va entre comillas.
- `informes\mapa-farmacias\notas_operaciones.csv`: notas fijas de Operaciones por número de cuenta.
- `informes\mapa-farmacias\alertas\alertas_<corte>.md`: las alertas de cada semana.
- Scripts de esta skill: `.claude\skills\mapa-farmacias-semanal\scripts\`. Son PowerShell 5.1 y usan Excel por COM, porque no hay Python.

La semana anterior es la carpeta más reciente de `datos\`, y su foto es la más reciente de `fotos\`.

## Paso 1: pedir los archivos

Antes de tocar nada, mirar la carpeta de la última corrida para saber qué se usó y pedirle al usuario, en un solo mensaje, los archivos de esta semana:

1. **Excel de BHUB** `cuentas_sin_imei_AAAA-MM-DD.xlsx`, con las columnas «Información Operaciones» y «Categoría» completadas por Operaciones. Sin esto no hay Aprobadas.
2. **Export del CRM Odoo** «CRM Odoo Leadoportunidad (crm.lead).xlsx», bajado el mismo día. De ahí salen el CUIT y la droguería nodo de todos los estados.
3. **Legajos «Observado cuenta básica»** (xlsx o csv), opcional, para contrastar los observados de Power BI.
4. **Valores nuevos del tiempo promedio de alta** (Looker Studio «EXT - AR AC Farmapay B2B», página Gestión), opcional. Si no llegan, el gráfico queda como está y se avisa.
5. Confirmar que **Chrome está abierto con la sesión de Farmapay** en Power BI, y pedir que **no copie nada en la PC durante unos 20 minutos**, porque la extracción usa el portapapeles.

Los archivos suelen quedar en `C:\Users\<usuario>\Downloads`. Si ya están ahí con fecha de hoy, ofrecer usarlos en lugar de esperar. Antes de seguir, revisar que el Excel de BHUB tenga fecha de corte y el resumen («Cuentas PV activas», «Sin IMEI», «Nuevas vs.», «Resueltas vs.»).

La fecha de corte del reporte es el día en que se corre la actualización. Crear `informes\mapa-farmacias\datos\<corte>\extraccion\`.

## Paso 2: leer los archivos

```powershell
$sk = ".claude\skills\mapa-farmacias-semanal\scripts"; $d = "informes\mapa-farmacias\datos\<corte>"
& "$sk\leer_bhub.ps1" -Excel "<cuentas_sin_imei_...xlsx>" -Salida "$d\sin_imei.csv" -Notas "informes\mapa-farmacias\notas_operaciones.csv"
& "$sk\exportar_crm.ps1" -Excel "<CRM Odoo Leadoportunidad (crm.lead).xlsx>" -Salida "$d\crm_lead.txt"
```

Revisar la salida: cantidad de cuentas por agrupación y las cuentas que quedaron fuera de análisis. Si aparece una agrupación que no está en la lista conocida, hay que sumarla al filtro y a la tabla del reporte. Ya pasó con «Demora mayor a 7 días (revisar)».

## Paso 3: bajar los listados de Power BI

Leer `references/power-bi-extraccion.md`, que tiene las URL, el código para pegar en la página, cómo operar los filtros sin que fallen y el orden de los listados. Primero hay que calcular los rangos de fecha:

```powershell
& "$sk\rangos_fechas.ps1" -Corte <corte> -UltimoDato <último día con datos de Fecha de Alta en Power BI>
```

Controles que hay que hacer mientras se baja:
- Cada listado completo: `n = aria-rowcount − 2`.
- La suma de leads de los 5 rangos de antigüedad tiene que dar igual al total de V2.
- V2 = AF + OB + PF + Envío datos complementarios.

Si Power BI cambió (columnas, filtros, fechas por defecto), adaptar y anotarlo para las alertas. Leer también el total del mes en curso en la página Altas.

## Paso 4: armar los datos y la foto

```powershell
& "$sk\armar_datos.ps1" -Corte <corte> -Repo . -Anterior "informes\mapa-farmacias\datos\<corte anterior>" -Salida $d -MesParcial <AAAA-MM> -AltasMesParcial <n> [-AltasMesAnterior <total final si cambió el mes>]
& "$sk\armar_stock.ps1" -Repo . -FotoAnterior "informes\mapa-farmacias\fotos\foto_<corte anterior>.csv" -FotoActual "informes\mapa-farmacias\fotos\foto_<corte>.csv" -Salida $d
```

- `armar_datos.ps1` resuelve la droguería en este orden: corrección fija del usuario → CRM por CUIT → lo resuelto la semana anterior → CRM por nombre en la misma etapa. Escribe los CSV del reporte y la foto.
- `armar_stock.ps1` arma el cuadro: stock inicial (foto anterior), entradas, salidas y stock final. Nuevas y En alta cuentan leads; el resto cuenta cuentas. Si un estado no cierra, avisa.
- Si llegaron valores de tiempo de alta, actualizar `tiempo_alta.csv` en la carpeta del corte.
- Evolutivo por estado: `& "$sk\armar_evolutivo.ps1" -Repo . -Datos $d -Corte <corte>`. Escribe `evolutivo_semanal.csv` (una fila por estado y por foto semanal, desde `stock_base_*.csv`) y `evolutivo_mensual.csv`.
  - Hasta nov-2026, la serie mensual sale reconstruida de `informes\mapa-farmacias\historia_funnel_por_mes_2026-12-01.txt`: el Export funnel bajado por mes de Fecha de Alta. No hay que volver a bajarlo.
  - Desde dic-2026, cada mes toma la última foto semanal de ese mes.
  - Al cerrar cada mes, sumar una fila a `informes\mapa-farmacias\cobros_mensual.csv` con las farmacias que tuvieron al menos un cobro ese mes. El dato sale de Power BI, página «Transacciones - Detalle»:
    - Apretar «Seleccionar todo» en los medios de pago, para incluir botón, pago electrónico y QR.
    - Dejar solo la métrica «Cant. farmacias» y leer la columna Total del mes.
    - Esta serie no es igual a En uso, porque En uso es una ventana móvil de 30 días: en nov-2026 fueron 1.987 cobros contra 2.272 En uso.

## Paso 5: alertas de inconsistencias

```powershell
& "$sk\alertas.ps1" -Repo . -Datos $d -Corte <corte> -Anterior "informes\mapa-farmacias\datos\<corte anterior>" [-ExcelObservados "<legajos observados>"]
```

Escribe `informes\mapa-farmacias\alertas\alertas_<corte>.md` con estos chequeos:
1. Pendiente de firma, Observado y Envío datos complementarios sin CUIT o sin droguería. En esas etapas la droguería ya tiene que estar cargada.
2. Anterior a firma sin droguería: es esperable, solo se informa la cantidad.
3. Por activar, En uso y Sin uso sin CUIT o sin droguería. Son las filas en rojo del reporte.
4. Aprobadas sin IMEI con más de 7 días o sin información de Operaciones, y las que no tienen droguería.
5. Etapa distinta entre Power BI y el CRM (por ejemplo, aprobada en el CRM pero en pendiente de firma en Power BI, o un prelead).
6. El mismo CUIT en más de un estado.
7. Observados: diferencias entre Power BI y el Excel de legajos.
8. Posibles cambios de nombre en el CRM, que cuentan como una salida más una entrada.

Sumar a mano lo que los scripts no ven: cambios en Power BI, listados que no cerraron o archivos que faltaron.

Las alertas se le **mandan al usuario en el mensaje final**, agrupadas por owner (Comercial, Compliance, Operaciones, Growth), con los casos concretos (farmacia, CUIT, qué falta) y el link al archivo. Para cada caso de droguería o CUIT faltante, ofrecer cargarlo en `correcciones_crm.csv` en cuanto el usuario pase el dato. Así se aplica solo desde la próxima corrida y no hay que volver a pedirlo.

## Paso 6: publicar y verificar

Seguir `references/reporte.md`: subir los CSV, actualizar los datasets y las fechas del texto, y revisar en Chrome. No hace falta pedir permiso para republicar si el reporte sigue privado o compartido con personas concretas, como ahora. Si pasó a público, pedir el OK antes.

## Paso 7: cerrar

- Actualizar `informes\mapa-farmacias\README.md` solo si cambió algo del proceso.
- **Mensaje final al usuario:**
  - El link del reporte.
  - El cuadro de stock (inicial, entradas, salidas, final y variación) con dos o tres lecturas: qué empujó cada movimiento.
  - Las alertas agrupadas por owner.
  - Lo que no se pudo actualizar y por qué.

## Criterios y decisiones ya tomadas (no reabrir)

- Base de comparación: siempre la foto de la semana anterior. Los datos del 10/11/2026 no son confiables.
- En uso / Sin uso usan ventana móvil de 30 días.
- Fuera de análisis en Aprobadas: Soy tu Farmacia, Le Pain Quotidien, Openpass, Metafar (marcadas «No considerar») y Antigua Farmacia Pinal (15498, aprobada por error, sigue en alta).
- «Suiza» y «Suizo Argentina» son droguerías distintas, una regional y otra nacional. No unificarlas.
- Pendiente de firma, Observado y Envío datos complementarios no deberían quedar sin droguería: si falta, es alerta.
- Las farmacias se siguen por nombre normalizado, porque en Nuevas casi nadie tiene CUIT en Power BI hasta que se aprueba. Aprobadas se sigue por número de cuenta BHUB.
- Owners: Nuevas → Comercial; En alta → Compliance; Aprobadas → Operaciones; Por activar, En uso y Sin uso → Growth.
