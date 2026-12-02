# Extracción de Power BI (Export funnel y Altas)

Se hace en **Claude in Chrome** (el Chrome del usuario, con la sesión de Farmapay). El navegador integrado no conserva el login de Power BI.

- Export funnel: https://app.powerbi.com/groups/dad96be1-3685-42a9-ac60-c6365b097f01/reports/8c7ef3c0-fa6f-4c49-b740-4b1905130e19/bc7ba6b2e96ff52efd54?experience=power-bi
- Altas: https://app.powerbi.com/groups/dad96be1-3685-42a9-ac60-c6365b097f01/reports/8c7ef3c0-fa6f-4c49-b740-4b1905130e19/706f67db4b4ee6540c88?experience=power-bi

Power BI tarda en cargar, a veces más de un minuto. Si se queda en el logo, volver a navegar a la URL sin `clientSideAuth`.

## Antes de empezar

- **Pedirle al usuario que no copie nada en la PC durante unos 20 minutos.** Los listados se pasan por el portapapeles y cualquier copia suya los pisa. Si el texto copiado no empieza con `##TAG`, se repite la copia.
- Arriba de la página dice «Datos actualizados el …». Anotar esa fecha y el **último día con datos** de Fecha de Alta: es el máximo que acepta el slicer, que figura en el `aria-label` del input de fecha.
- Revisar los encabezados de la tabla. Al 24/11 eran: `Nombre | CUIT | vat | Está en nubceo? | Avg trx Farmapay 30 ds | Avg trx cuenta 30 ds | Q trx 30ds | Legajo aprobado | estado | Funnel total leads`. `__clip` saca «vat» para que los scripts reciban `Nombre, CUIT, nubceo, 3 de trx, legajo aprobado, estado, leads`. **Si las columnas cambian, ajustar `__clip` antes de seguir y avisar al usuario.**
- El rango de Fecha de Alta por defecto puede no ser el completo (al 24/11 arrancaba el 01/01/2026). Siempre arrancar desde el **15/10/2024**.

## Funciones de la página (pegar con `javascript_tool` una vez cargada)

```js
window.__harv = async function(label, maxMs){ maxMs = maxMs || 38000; const sleep=ms=>new Promise(r=>setTimeout(r,ms)); const N=x=>(x||'').replace(/ /g,' ').replace(/\s+/g,' ').trim(); const g=[...document.querySelectorAll('[role=grid]')].find(x=>/Legajo/.test(x.innerText.slice(0,600))); const s=g.querySelector('.mid-viewport'); if(!window.__m || window.__m.label!==label){ window.__m={label, map:new Map()}; s.scrollTop=0; await sleep(1500);} const t0=Date.now(); let done=false; const harvest=()=>{ g.querySelectorAll('[role=row]').forEach(r=>{ const i=r.getAttribute('aria-rowindex'); const c=[...r.querySelectorAll('[role=gridcell]')].map(x=>N(x.innerText)); if(i && c.length>3) window.__m.map.set(+i, c.slice(1)); }); }; while(Date.now()-t0<maxMs){ harvest(); if(s.scrollTop+s.clientHeight>=s.scrollHeight-2){ await sleep(800); harvest(); if(s.scrollTop+s.clientHeight>=s.scrollHeight-2){ done=true; break; } } s.scrollTop+=Math.max(60, s.clientHeight*0.5); await sleep(450); harvest(); } const rows=[...window.__m.map.entries()].sort((a,b)=>a[0]-b[0]).map(e=>e[1]).filter(r=>r[0]); return {done, n:rows.length, rc:g.getAttribute('aria-rowcount')}; };
window.__clip = function(tag){ const rows=[...window.__m.map.entries()].sort((a,b)=>a[0]-b[0]).map(e=>e[1]).filter(r=>r[0]).map(r=>{ const c=r.slice(); c.splice(2,1); return c; }); const txt=rows.map(r=>r.join('\t')).join('\n'); let ta=document.getElementById('__cc'); if(!ta){ ta=document.createElement('textarea'); ta.id='__cc'; ta.style.cssText='position:fixed;top:10px;left:10px;width:200px;height:60px;z-index:999999'; document.body.appendChild(ta);} ta.value='##'+tag+'\n'+txt+'\n##END'; ta.focus(); ta.select(); return rows.length; };
window.__st = function(){ const d=[...document.querySelectorAll('input')].filter(i=>/Fecha/.test(i.getAttribute('aria-label')||'')).map(i=>i.value).join(' a '); const sel=[...document.querySelectorAll('[aria-checked=true]')].map(x=>x.innerText.trim()).filter(Boolean).join(','); return d+' | '+sel; };
window.__foc = function(cual){ const i=[...document.querySelectorAll('input')].find(i=>(cual==='ini'?/Fecha de inicio/:/Fecha de finalizaci/).test(i.getAttribute('aria-label')||'')); i.focus(); i.select(); return document.activeElement===i; };
window.__fo = function(name){ const e=[...document.querySelectorAll('[role=checkbox]')].filter(e=>e.innerText && e.innerText.trim()===name && e.getBoundingClientRect().height>0)[0]; if(!e) return false; e.focus(); return document.activeElement===e; };
'ok'
```

- `__harv(tag)` recorre la tabla virtualizada. Si devuelve `done:false`, se vuelve a llamar con el mismo tag (sigue donde quedó). Está completa cuando `n = rc - 2`, porque `rc` cuenta el encabezado y la fila de total. Si faltan las primeras filas, hacer `scrollTop=0`, esperar 1,5 s y cosechar de nuevo.
- `__st()` devuelve las fechas y los grupos marcados. **Verificar siempre antes de cosechar** que esté marcado solo el grupo que corresponde.

## Cómo operar los controles (lo que funciona)

- **Grupo funnel:** enfocar la casilla con `__fo('nombre')` y apretar `space` con `computer key`. Los clics por coordenada fallan: el layout se mueve y una barra flotante de otro visual tapa las casillas. Antes de marcar otro grupo, desmarcar el anterior (las selecciones se combinan).
- **Fechas:** `__foc('ini')` o `__foc('fin')`, escribir la fecha (`dd/mm/aaaa`), `Enter`, y después `Escape` para cerrar el calendario. Si la fecha de fin queda antes que la de inicio, Power BI la ignora: en el rango «más de 180» poner primero el inicio.
- **Copiar:** `__clip('TAG')`, después clic en el textarea (arriba a la izquierda, ~110,40), `ctrl+a` y `ctrl+c`. Guardar con PowerShell:

```powershell
$c = Get-Clipboard -Raw; $tag = ($c -split "`n")[0].Trim().Trim('#')
if ($c -notlike '##*') { throw 'El portapapeles no tiene el listado: repetir la copia' }
[IO.File]::WriteAllText("<carpeta extraccion>\$tag.txt", $c, (New-Object Text.UTF8Encoding $false)); "$tag: " + (($c -split "`n").Count - 2)
```

## Listados a bajar (en este orden)

Con Fecha de Alta desde el 15/10/2024 hasta el último día con datos:

| TAG | Grupo funnel | Control |
|---|---|---|
| AF | anterior a firma | |
| OB | observado | |
| PF | pendiente de firma | |
| V2 | en procesoV2 | Total V2 = AF + OB + PF + Envío Datos Complementarios |

Con «en procesoV2» todavía marcado, los rangos de antigüedad. Las fechas salen de `scripts\rangos_fechas.ps1 -Corte <corte> -UltimoDato <último día>`:

| TAG | Rango |
|---|---|
| B0_30, B31_60, B61_90, B91_180, B180 | según `rangos_fechas.ps1`. La suma de leads de los 5 rangos debe dar el total de V2 |

Volver el rango a 15/10/2024 → último día, desmarcar V2 y bajar uno por uno:

| TAG | Grupo funnel |
|---|---|
| V1 | en procesov1 |
| PA | por activar |
| SU | sin uso |
| EU | en uso (≈2.200 filas: llamar `__harv('EU')` 5 o 6 veces) |

Sin ningún grupo marcado, con las fechas de `rangos_fechas.ps1`:

| TAG | Fechas |
|---|---|
| N30 | últimos 30 días |
| N7 | últimos 7 días |

## Página Altas (tendencia mensual)

El gráfico de línea deja leer los valores en el DOM: buscar el `svg` más ancho, tomar sus `<text>` numéricos y ordenarlos por posición x. El de más a la derecha es el mes en curso (parcial). Si cambió el mes, anotar también el total final del mes anterior. Desde el 24/11 el gráfico arranca en 01/2026; los meses anteriores ya están guardados en `altas_mes.csv`.
