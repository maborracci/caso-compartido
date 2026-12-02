<#
  Arma los datos del evolutivo por estado del Mapa de Farmacias.
  - evolutivo_semanal.csv: stock real de cada estado en cada foto semanal (stock_base_<fecha>.csv de informes\mapa-farmacias).
  - evolutivo_mensual.csv: series a fin de cada mes desde ene-2025.
      Hasta nov-2026 se reconstruyen con historia_funnel_por_mes_*.txt (Export funnel de Power BI bajado por mes de Fecha de Alta):
        en_proceso = leads con Fecha de Alta hasta fin de mes que a esa fecha no tenían legajo aprobado
                     (los que hoy siguen en alta + los aprobados después). No incluye leads que se cayeron del embudo ni Digi V1:
                     es un piso, no el stock exacto de cada mes.
        aprobadas  = leads con legajo aprobado hasta fin de mes (Por activar + En uso + Sin uso de hoy).
      Desde dic-2026, cada mes toma la última foto semanal de ese mes (stock real).
      farmacias_cobro = farmacias con al menos un cobro en el mes, todos los medios de pago (cobros_mensual.csv, Power BI Transacciones - Detalle,
                     botón «Seleccionar todo», métrica Cant. farmacias). Se parece a En uso pero no es igual: En uso es ventana móvil de 30 días.
  Uso: .\armar_evolutivo.ps1 -Repo <repo> -Datos <datos\2026-11-30> -Corte 2026-11-30
#>
param([Parameter(Mandatory)][string]$Repo, [Parameter(Mandatory)][string]$Datos, [Parameter(Mandatory)][datetime]$Corte)
. "$PSScriptRoot\comun.ps1"
$base = Join-Path $Repo 'informes\mapa-farmacias'

# ---------- Semanal (fotos reales) ----------
$sem = @(); $lin = @('fecha,estado_id,estado,n')
foreach ($f in (Get-ChildItem $base -Filter 'stock_base_*.csv' | Sort-Object Name)) {
  $fe = $f.BaseName -replace '^stock_base_', ''
  foreach ($r in (Import-Csv $f.FullName -Encoding UTF8)) { $lin += ($fe, $r.estado_id, (Q $r.estado), $r.stock_inicial) -join ','; $sem += [pscustomobject]@{ fecha = [datetime]$fe; id = $r.estado_id; n = [int]$r.stock_inicial } }
}
EscribirCsv (Join-Path $Datos 'evolutivo_semanal.csv') $lin
"semanal: $($lin.Count - 1) filas"

# ---------- Mensual ----------
$hf = Get-ChildItem $base -Filter 'historia_funnel_por_mes_*.txt' | Sort-Object Name | Select-Object -Last 1
$enProc = '^(Alta en proceso|Envío Datos Complementarios)'
$hist = foreach ($l in [IO.File]::ReadAllLines($hf.FullName, $script:enc)) {
  if (-not $l -or $l -like '##*') { continue }; $p = $l -split "`t"
  $est = N $p[8]; $leg = ParseD $p[7]
  if (-not $leg -and $est -notmatch $enProc) { continue }   # Activa, Digi V1, preleads
  $m = if ($p[0] -eq '2024-12') { [datetime]'2024-12-01' } else { [datetime]"$($p[0])-01" }
  $n = 1; if ($p[9] -match '^\d+$') { $n = [int]$p[9] }
  [pscustomobject]@{ alta = $m; leg = $leg; n = $n }
}
$finHist = [datetime]'2026-11-30'
$qr = @{}; $qf = Join-Path $base 'cobros_mensual.csv'; if (Test-Path $qf) { Import-Csv $qf -Encoding UTF8 | ForEach-Object { $qr[$_.mes] = $_.farmacias_cobro } }
$lin = @('mes,mes_completo,fuente,en_proceso,aprobadas,farmacias_cobro')
$m = [datetime]::new(2025, 1, 1)
while ($m -le $Corte) {
  $fin = $m.AddMonths(1).AddDays(-1); $completo = if ($fin -le $Corte) { 'Sí' } else { 'No' }; if ($fin -gt $Corte) { $fin = $Corte }
  $k = $m.ToString('yyyy-MM-dd'); $q = if ($qr.ContainsKey($k)) { $qr[$k] } else { '' }
  if ($fin -le $finHist) {
    $ep = ($hist | Where-Object { $_.alta -le $fin -and (-not $_.leg -or $_.leg -gt $fin) } | Measure-Object n -Sum).Sum
    $ap = ($hist | Where-Object { $_.leg -and $_.leg -le $fin } | Measure-Object n -Sum).Sum
    $fu = 'reconstruido'
  } else {
    $ult = $sem | Where-Object { $_.fecha -ge $m -and $_.fecha -le $fin } | Sort-Object fecha | Select-Object -Last 1
    if (-not $ult) { $m = $m.AddMonths(1); continue }
    $foto = $sem | Where-Object { $_.fecha -eq $ult.fecha }
    $ep = ($foto | Where-Object { $_.id -in 'nuevas', 'en_alta' } | Measure-Object n -Sum).Sum
    $ap = ($foto | Where-Object { $_.id -in 'por_activar', 'en_uso', 'sin_uso' } | Measure-Object n -Sum).Sum
    $fu = 'foto ' + $ult.fecha.ToString('dd/MM')
  }
  $lin += ($k, $completo, (Q $fu), [int]$ep, [int]$ap, $q) -join ','
  $m = $m.AddMonths(1)
}
EscribirCsv (Join-Path $Datos 'evolutivo_mensual.csv') $lin
$lin