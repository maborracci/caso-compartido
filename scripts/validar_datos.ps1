# Controla la consistencia de los datos de un corte del Pareto antes de mandarlo.
# Escribe una línea por hallazgo ("BLOQUEA: ..." o "REVISAR: ...") y, con -OutHtml, un fragmento <ul> para el mail
# (vacío si no hay hallazgos). Sale con código 2 si hay algún hallazgo que bloquea el envío.
#   BLOQUEA: las cifras del informe no serían confiables (sumas que no cierran, criterio de filtros distinto).
#   REVISAR: el informe se puede mandar, pero hay datos raros que conviene mirar en Power BI o en el CRM.
param(
  [string]$ExportFile,          # detalle.xlsx (Detalle Pareto)
  [string]$ResumenJson,         # resumen_al_<corte>.json recién generado
  [string]$BrutoFile,           # bruto.xlsx (Transacciones - Detalle), opcional
  [string]$ResumenAnterior,     # resumen_al_<corte anterior>.json, opcional
  [string]$ListadoAnterior,     # Farmacias_por_grupo_Pareto_al_<corte anterior>.xlsx, opcional
  [int]$CuentasTarjeta = 0,     # tarjeta "# cuentas con trx" de Analisis Pareto, 0 = no controlar
  [string]$FechaDatos,          # "Datos actualizados el" de Power BI, dd/mm/aaaa, opcional
  [string]$OutHtml
)

. (Join-Path $PSScriptRoot 'pareto_comun.ps1')
$ci = [Globalization.CultureInfo]'es-AR'
function N($v) { ([double]$v).ToString('N0', $ci) }
function P($v) { ([double]$v).ToString('N1', $ci) + '%' }
function Lista($items, $max = 5) {
  $n = @($items)
  $txt = ($n | Select-Object -First $max) -join ', '
  if ($n.Count -gt $max) { $txt += " y $($n.Count - $max) más" }
  $txt
}

$hallazgos = New-Object System.Collections.ArrayList
function Add-Hallazgo([string]$nivel, [string]$texto) { [void]$hallazgos.Add([pscustomobject]@{ Nivel = $nivel; Texto = $texto }) }

$todas = @(Read-DetallePareto $ExportFile)
$farm = @($todas | Where-Object { -not $_.EsDrogueria })
$drog = @($todas | Where-Object EsDrogueria)
$pie = Read-TotalDetalle $ExportFile
$res = Get-Content $ResumenJson -Raw -Encoding UTF8 | ConvertFrom-Json
$sumaTrx = ($todas | Measure-Object Trx -Sum).Sum

# 1. Sumas que tienen que cerrar
if ($null -eq $pie.Trx) {
  Add-Hallazgo 'BLOQUEA' 'La exportación de Detalle Pareto no trae la fila Total: no se puede controlar que esté completa.'
} elseif ([double]$pie.Trx -ne $sumaTrx) {
  Add-Hallazgo 'BLOQUEA' "La suma de transacciones de las filas ($(N $sumaTrx)) no coincide con el Total de Power BI ($(N $pie.Trx)): la exportación puede estar cortada."
}
if (($res.total.transacciones + $res.droguerias_excluidas.transacciones) -ne $sumaTrx) {
  Add-Hallazgo 'BLOQUEA' "El resumen ($(N $res.total.transacciones) + $(N $res.droguerias_excluidas.transacciones) de droguerías) no coincide con la exportación ($(N $sumaTrx))."
}

# 2. Criterio de filtros (pie "Filtros aplicados" de la exportación)
if ($pie.Filtros) {
  $faltan = @('Activa', 'Aprobado Datos Complementarios', 'Aprobado Datos Rendimiento', 'Cliente aprobado', 'Cuenta Aprobada', 'Envío Datos Rendimiento') | Where-Object { $pie.Filtros -notmatch [regex]::Escape($_) }
  if ($faltan) { Add-Hallazgo 'BLOQUEA' "Faltan estados aprobados en el filtro Estado lead: $($faltan -join ', ')." }
  foreach ($e in 'En onboarding', 'Pre leads', 'MQL') {
    if ($pie.Filtros -match [regex]::Escape($e)) { Add-Hallazgo 'BLOQUEA' "El filtro Estado lead incluye '$e', que no es un estado aprobado." }
  }
  if ($pie.Filtros -notmatch '15/10/2024') { Add-Hallazgo 'BLOQUEA' 'La Fecha de Alta no arranca el 15/10/2024: el corte no incluiría todas las altas.' }
} else {
  Add-Hallazgo 'REVISAR' 'La exportación no trae el pie "Filtros aplicados": no se pudo confirmar el criterio del corte.'
}

# 3. Tarjeta de Power BI y antigüedad de los datos
# La tarjeta cuenta todas las cuentas del filtro (también las de 0 o menos transacciones),
# así que se compara con la cantidad de filas de la exportación, droguerías incluidas.
if ($CuentasTarjeta -gt 0) {
  if ([math]::Abs($todas.Count - $CuentasTarjeta) / $CuentasTarjeta -gt 0.01) {
    Add-Hallazgo 'REVISAR' "La tarjeta '# cuentas con trx' de Analisis Pareto dice $(N $CuentasTarjeta) y la exportación tiene $(N $todas.Count) cuentas: puede que la exportación no tenga los mismos filtros."
  }
}
if ($FechaDatos) {
  $fd = [datetime]::ParseExact($FechaDatos, 'dd/MM/yyyy', $ci)
  $dias = ((Get-Date).Date - $fd).Days
  if ($dias -gt 3) { Add-Hallazgo 'REVISAR' "Los datos de Power BI son del $FechaDatos ($dias días atrás): puede haber fallado la actualización." }
}

# 4. Calidad de los registros
$dupCuenta = @($todas | Group-Object Cuenta | Where-Object Count -gt 1)
if ($dupCuenta) { Add-Hallazgo 'REVISAR' "Números de cuenta repetidos ($($dupCuenta.Count)):$(Lista ($dupCuenta | ForEach-Object Name))." }
$cuitMal = @($farm | Where-Object { $_.Cuit -notmatch '^\d{11}$' })
if ($cuitMal) { Add-Hallazgo 'REVISAR' "Farmacias con CUIT vacío o sin 11 dígitos, que no cruzan con el importe bruto ($($cuitMal.Count)): $(Lista ($cuitMal | ForEach-Object Nombre))." }
$dupCuit = @($farm | Where-Object { $_.Cuit -match '^\d{11}$' } | Group-Object Cuit | Where-Object Count -gt 1)
if ($dupCuit) { Add-Hallazgo 'REVISAR' "CUIT en más de una cuenta ($($dupCuit.Count)); el ticket por grupo los cuenta una sola vez: $(Lista ($dupCuit | ForEach-Object { $_.Group[0].Nombre }))." }
$sinNombre = @($farm | Where-Object { -not $_.Nombre.Trim() })
if ($sinNombre) { Add-Hallazgo 'REVISAR' "Cuentas sin nombre ($($sinNombre.Count)): $(Lista ($sinNombre | ForEach-Object Cuenta))." }
$prev = $null
if ($ListadoAnterior) { $prev = Read-ListadoPareto $ListadoAnterior }
$sinProv = @($farm | Where-Object { -not $_.Provincia.Trim() })
if ($sinProv) {
  $antes = ''
  if ($prev) { $antes = " En el corte anterior eran $(N @($prev.Values | Where-Object { -not $_.Provincia.Trim() }).Count)." }
  Add-Hallazgo 'REVISAR' "Farmacias sin provincia cargada: $(N $sinProv.Count) ($(P (100 * $sinProv.Count / $farm.Count)) del listado). Growth no las puede asignar por zona.$antes"
}
$trxNeg = @($farm | Where-Object { $_.Trx -lt 0 })
if ($trxNeg) { Add-Hallazgo 'REVISAR' "Farmacias con transacciones negativas, más anulaciones que operaciones ($($trxNeg.Count)): $(Lista ($trxNeg | ForEach-Object { "$($_.Nombre) ($(N $_.Trx))" }))." }
$grupoSinTrx = @($farm | Where-Object { $_.Grupo -ne 'SinTrx' -and $_.Trx -le 0 })
if ($grupoSinTrx) { Add-Hallazgo 'REVISAR' "Farmacias en un grupo G1 a G5 sin ninguna transacción ($($grupoSinTrx.Count)): $(Lista ($grupoSinTrx | ForEach-Object { "$($_.Nombre) ($($_.Grupo))" }))." }
$netoRaro = @($farm | Where-Object { $_.ImporteNeto -lt -500000000 } | Sort-Object ImporteNeto)
if ($netoRaro) { Add-Hallazgo 'REVISAR' "Importe neto muy negativo (menos de -$(N 500000000)) en cuentas que no se llaman Droguería; podrían ser droguerías mal nombradas: $(Lista ($netoRaro | ForEach-Object { "$($_.Nombre) ($(N $_.ImporteNeto))" }))." }

# 5. Comparación con el corte anterior
if ($ResumenAnterior) {
  $ant = Get-Content $ResumenAnterior -Raw -Encoding UTF8 | ConvertFrom-Json
  $d = $res.total.transacciones - $ant.total.transacciones
  if ($d -lt 0) {
    $nivel = $(if (-$d / $ant.total.transacciones -gt 0.01) { 'BLOQUEA' } else { 'REVISAR' })
    Add-Hallazgo $nivel "Las transacciones acumuladas bajaron respecto del corte anterior ($(N $ant.total.transacciones) → $(N $res.total.transacciones)); un acumulado no debería bajar."
  }
  if ($res.droguerias_excluidas.cuentas -ne $ant.droguerias_excluidas.cuentas) {
    Add-Hallazgo 'REVISAR' "Cambió la cantidad de droguerías excluidas ($($ant.droguerias_excluidas.cuentas) → $($res.droguerias_excluidas.cuentas))."
  }
  if ($res.ticket_bruto -and $ant.ticket_bruto) {
    $r1 = 100 * $res.ticket_bruto.total.transacciones / $res.total.transacciones
    $r0 = 100 * $ant.ticket_bruto.total.transacciones / $ant.total.transacciones
    if ([math]::Abs($r1 - $r0) -gt 3) {
      Add-Hallazgo 'REVISAR' "La exportación de importe bruto cubre el $(P $r1) de las transacciones del Pareto (antes $(P $r0)): revisá los filtros de Medio de pago e Impacto de pago."
    }
  }
}
if ($prev) {
  $actual = @{}; foreach ($f in $farm) { $actual[$f.Cuenta] = $f }
  # Un acumulado puede bajar unas pocas transacciones por anulaciones: es normal y no se informa.
  # Se informa si la baja es grande en alguna farmacia o en total, porque suele indicar una recarga de datos.
  $bajaron = @($farm | Where-Object { $prev.ContainsKey($_.Cuenta) -and $_.Trx -lt $prev[$_.Cuenta].Trx } | Sort-Object { $_.Trx - $prev[$_.Cuenta].Trx })
  if ($bajaron) {
    $perdidas = ($bajaron | ForEach-Object { $prev[$_.Cuenta].Trx - $_.Trx } | Measure-Object -Sum).Sum
    $mayor = $prev[$bajaron[0].Cuenta].Trx - $bajaron[0].Trx
    if ($mayor -gt 20 -or $perdidas -gt 200) {
      Add-Hallazgo 'REVISAR' "Farmacias con menos transacciones acumuladas que en el corte anterior: $($bajaron.Count), $(N $perdidas) transacciones en total. Las mayores bajas: $(Lista ($bajaron | ForEach-Object { "$($_.Nombre) ($(N ($_.Trx - $prev[$_.Cuenta].Trx)))" }) 3)."
    }
  }
  $salieron = @($prev.Keys | Where-Object { -not $actual.ContainsKey($_) } | ForEach-Object { $prev[$_] } | Sort-Object Trx -Descending)
  if ($salieron) { Add-Hallazgo 'REVISAR' "Farmacias del corte anterior que ya no figuran como aprobadas ($($salieron.Count)); revisar si cambió el estado en el CRM: $(Lista ($salieron | ForEach-Object { "$($_.Nombre) ($(N $_.Trx) trx)" }))." }
  $volvieron = @($farm | Where-Object { $_.Grupo -eq 'SinTrx' -and $prev.ContainsKey($_.Cuenta) -and $_.Trx -gt $prev[$_.Cuenta].Trx })
  if ($volvieron) { Add-Hallazgo 'REVISAR' "Farmacias del grupo Sin trx que sumaron transacciones desde el corte anterior: $($volvieron.Count). O se reactivaron o el grupo se calcula con otro período; están marcadas en la hoja 'Prioridad de contacto'." }
}

# 6. Ticket con importe bruto
if ($res.ticket_bruto) {
  $sc = $res.ticket_bruto.sin_cruce.farmacias
  if ($sc / $farm.Count -gt 0.02) { Add-Hallazgo 'REVISAR' "Farmacias que no cruzan por CUIT con la exportación de importe bruto y quedan fuera del ticket: $sc ($(P (100 * $sc / $farm.Count)))." }
  $tot = $res.ticket_bruto.total.ticket
  foreach ($g in $res.ticket_bruto.grupos) {
    if ($g.ticket -and [math]::Abs($g.ticket / $tot - 1) -gt 0.2) {
      Add-Hallazgo 'REVISAR' "El ticket de $($g.grupo) (`$$(N $g.ticket)) se aleja más de 20% del total (`$$(N $tot)): revisá el dato antes de repetir que el ticket es parecido en todos los grupos."
    }
  }
}

$hallazgos = @($hallazgos | Where-Object Nivel -eq 'BLOQUEA') + @($hallazgos | Where-Object Nivel -ne 'BLOQUEA')
if ($OutHtml) {
  $html = ''
  if ($hallazgos) {
    $li = ($hallazgos | ForEach-Object { '<li>' + $(if ($_.Nivel -eq 'BLOQUEA') { '<b>Bloquea:</b> ' } else { '' }) + [Net.WebUtility]::HtmlEncode($_.Texto) + '</li>' }) -join "`n"
    $html = "<ul>`n$li`n</ul>"
  }
  [IO.File]::WriteAllText($OutHtml, $html, (New-Object Text.UTF8Encoding $true))
}
if (-not $hallazgos) { 'Sin inconsistencias.' }
$hallazgos | ForEach-Object { "$($_.Nivel): $($_.Texto)" }
if ($hallazgos | Where-Object Nivel -eq 'BLOQUEA') { exit 2 }
