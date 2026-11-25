---
name: pareto-growth
description: Genera el corte del análisis Pareto de farmacias de Farmapay desde Power BI y lo deja listo para compartir con el equipo Growth y priorizar contactos. Arma el Excel de farmacias por grupo con la hoja "Prioridad de contacto", actualiza el reporte para Dirección y la pestaña de reactivación, exporta los PDFs, controla inconsistencias en los datos y manda todo por mail con un apartado de inconsistencias en viñetas. Usala siempre que pidan el Pareto de cuentas o de farmacias, el corte semanal o mensual, el informe para Growth, el listado de farmacias por grupo, a quién contactar o reactivar, las farmacias Sin trx o el ticket promedio por grupo, o cuando corra la tarea de los lunes, aunque no nombren la skill.
---

# Pareto de farmacias para Growth

El objetivo es que el equipo Growth sepa a qué farmacias llamar esta semana y por qué. El corte sale del reporte "Farmapay" de Power BI.

Se generan cuatro archivos en `informes\`:
- el Excel de farmacias por grupo, con la hoja "Prioridad de contacto";
- el reporte para Dirección en PDF;
- la pestaña de reactivación en PDF;
- el resumen en JSON.

Los tres primeros salen en un mail a la usuaria (Ayelen, aborracci@farmapay.com.ar), que lo reenvía a Growth. Escribí el cuerpo para que se pueda reenviar tal cual.

Antes de mandar, controlá los datos. Si hay algo raro, va en el mail como viñetas: Growth va a actuar sobre esta lista y tiene que saber qué partes mirar con cuidado.

Escribí en español rioplatense. Formato de números: miles con punto, decimales con coma, porcentajes con un decimal.

## Criterio del corte (decidido por la usuaria; no lo cambies sin preguntarle)
- **Farmacias aprobadas.** En "Estado lead": Activa, Aprobado Datos Complementarios, Aprobado Datos Rendimiento, Cliente aprobado, Cuenta Aprobada y Envío Datos Rendimiento. "En onboarding" queda afuera.
- **Fecha de Alta** desde el 15/10/2024, para incluir todas las altas. Las transacciones son las acumuladas desde el inicio hasta la fecha de los datos.
- **Medida principal: transacciones.** El "$ Total" del Pareto es importe neto (cobros menos pagos a droguerías): va solo como dato secundario y nunca se usa para calcular ticket.
- **Ticket promedio por grupo.** Se calcula con el importe bruto de "Transacciones - Detalle" (Crédito, Débito y QR, sin transferencias), cruzado por CUIT. Que el ticket sea parecido en todos los grupos es un hallazgo central para la usuaria.
- **Droguerías.** Las cuentas con "Drogueria" en el nombre se excluyen; los scripts ya lo hacen y las listan aparte.

## Rutas
- **Proyecto:** `C:\Users\ayibo\OneDrive\Documents\GitHub\caso-compartido`, rama main.
- **Git:** no está en el PATH. Usá la versión más nueva de `%LOCALAPPDATA%\GitHubDesktop\app-*\resources\app\git\cmd\git.exe`.
- **Scripts** (PowerShell 5.1, en `scripts\`): `build_listado.ps1`, `resumen_pareto.ps1`, `validar_datos.ps1`, `guardar_pdf_export.ps1` y `enviar_informe.ps1`. Usan `pareto_comun.ps1`.
- **Carpeta de trabajo:** una subcarpeta nueva y vacía en tu scratchpad.
- **Nombres de archivo:** usan la fecha del corte en formato AAAA-MM-DD.

## Pasos

### 1. Sacar los datos de Power BI
Seguí `references/powerbi.md`. Al final tenés que tener:
- la fecha de los datos (C, la fecha del corte, es esa fecha menos un día);
- la tarjeta "# cuentas con trx";
- las transacciones mensuales de Sin trx del año;
- `detalle.xlsx` y `bruto.xlsx` en la carpeta de trabajo.

Siempre dejá Power BI con los valores predeterminados.

Si la fecha de los datos no es posterior al domingo pasado, los datos no cubren la semana. En una corrida a pedido, avisá y preguntá si se sigue igual. En la tarea de los lunes, seguí las instrucciones de la tarea.

### 2. Procesar
- **Corte anterior.** Es el `informes\resumen_al_*.json` más reciente con fecha de corte al menos 6 días antes de la actual, junto con su `Farmacias_por_grupo_Pareto_al_*.xlsx`. Growth lee "transacciones desde el corte anterior" como la actividad de la semana: con un corte de hace un día, la prioridad 1 queda casi vacía y no dice nada. Los cortes anteriores al 17/11/2026 usan otra fuente: no los compares ni los pases como anterior.
- **Excel:**
  ```
  powershell -File scripts\build_listado.ps1 -ExportFile <detalle.xlsx> -OutFile informes\Farmacias_por_grupo_Pareto_al_<AAAA-MM-DD>.xlsx -Periodo "Todas las transacciones desde el inicio hasta el dd/mm/aaaa" -ListadoAnterior <xlsx del corte anterior>
  ```
  Con `-ListadoAnterior` se arma la hoja "Prioridad de contacto" y la salida muestra cuántas farmacias hay en cada prioridad. Los criterios están comentados en el script. Si no hay corte anterior comparable, omití el parámetro: la prioridad 1 queda vacía y la hoja lo aclara.
- **Resumen:**
  ```
  powershell -File scripts\resumen_pareto.ps1 -ExportFile <detalle.xlsx> -BrutoFile <bruto.xlsx> -OutJson informes\resumen_al_<AAAA-MM-DD>.json
  ```

### 3. Controlar inconsistencias
```
powershell -File scripts\validar_datos.ps1 -ExportFile <detalle.xlsx> -ResumenJson informes\resumen_al_<AAAA-MM-DD>.json -ResumenAnterior <json anterior> -ListadoAnterior <xlsx anterior> -CuentasTarjeta <tarjeta> -FechaDatos <dd/mm/aaaa> -OutHtml <trabajo>\inconsistencias.html
```
El script devuelve una línea por hallazgo.
- **BLOQUEA** (sale con código 2): las cifras no son confiables. Por ejemplo, la exportación está cortada, el resumen no cierra o los filtros no son los del criterio. No mandes el informe ni commitees:
  - en una corrida a pedido, mostrá los hallazgos y proponé cómo resolverlos, por ejemplo volver a exportar;
  - en la tarea de los lunes, andá al paso de error.
- **REVISAR:** el informe sale igual, pero con estos datos en viñetas. Por ejemplo, farmacias sin provincia, transacciones negativas, farmacias que dejaron de figurar como aprobadas o Sin trx que volvieron a operar.

Agregá tus propias viñetas si notás algo raro que el script no mira. Por ejemplo, un salto grande en la serie mensual de Sin trx, o un mes que baja sin explicación. Usá el mismo tono: qué pasa, cuántas farmacias y qué conviene revisar.

### 4. Reporte para Dirección y PDFs
Seguí `references/reporte-doc.md`:
- actualizá las dos pestañas del doc y los tres gráficos;
- exportá `informes\Reporte_Pareto_Direccion_al_<AAAA-MM-DD>.pdf` y `informes\Reactivacion_Sin_trx_al_<AAAA-MM-DD>.pdf`.

### 5. Mail
Escribí el cuerpo en HTML en la carpeta de trabajo, con estas partes en orden:
1. **Saludo** que sirva para reenviar ("Hola:").
2. **Corte y criterio.** Fecha del corte y criterio en una oración: farmacias aprobadas, transacciones como medida principal, droguerías excluidas. Agregá la fecha de los datos de Power BI.
3. **Mensaje clave**, en tres viñetas:
   - concentración de G1+G2 (farmacias y % de transacciones);
   - frecuencia de G1 contra G5, con el rango de tickets;
   - evolución de Sin trx en el año.
4. **Comparación** con el corte anterior en una línea, si es comparable.
5. **"Para Growth: a quién contactar primero".** Una viñeta por prioridad, con la cantidad de farmacias y qué hacer:
   - en la prioridad 1, nombrá hasta 5 farmacias con el cambio de grupo;
   - en la 2, las 3 primeras por transacciones históricas.

   Cerrá con: la lista completa está en la hoja "Prioridad de contacto" del Excel, con columnas para Responsable, Estado y Notas.
6. **Ticket promedio por grupo:** una tabla con `ticket_bruto`.
7. **"Inconsistencias en los datos":** el contenido de `inconsistencias.html` más tus viñetas. Si no hay ninguna, poné una línea: "No se encontraron inconsistencias en los datos".
8. **Adjuntos**, una línea cada uno.
9. **Link** al reporte online: https://claude.ai/artifact/FcMermddqB2HmBMXez4uTF.

Mandalo así:
```
powershell -File scripts\enviar_informe.ps1 -Subject "Informe Pareto de cuentas: corte al dd/mm/aaaa" -HtmlBodyPath <html> -Attachments "<pdf principal>,<pdf reactivación>,<xlsx>"
```
Los adjuntos van en un solo texto separado por comas, con rutas absolutas: con `powershell -File` una lista sin comillas llega como un único valor.
El destinatario está fijo en el script. No lo cambies ni agregues otros: la usuaria eligió recibirlo ella y reenviarlo.

### 6. Commit (solo si el mail salió)
- Agregá únicamente los cuatro archivos del corte con `git add -- <archivos>`, más los cambios de `scripts\` o de esta skill si hiciste alguno.
- Nunca uses `git add .` ni `-A`: hay archivos sin versionar que no son de este trabajo.
- Mensaje: "Corte semanal Pareto al dd/mm/aaaa". En el cuerpo, una línea con transacciones, farmacias con trx, farmacias Sin trx y la cantidad de inconsistencias informadas.
- No hagas push. La usuaria lo hace desde GitHub Desktop.

## Si algo falla
- No mandes cifras parciales.
- Restablecé Power BI si quedó con filtros.
- No commitees un corte incompleto.
- En una corrida a pedido, contá en qué paso falló y qué proponés.
- En la tarea de los lunes, seguí su paso de error.

## Al terminar
Contale a la usuaria en pocas líneas:
- fecha del corte;
- las tres cifras clave;
- cuántas farmacias hay en cada prioridad;
- las inconsistencias informadas;
- si salió el mail y con qué adjuntos;
- el hash del commit.
