# Lee la exportación de "Detalle Pareto" y escribe un JSON con los KPIs por grupo, la curva acumulada
# por transacciones y el top 20 de reactivación de "Sin trx". Las droguerías se excluyen y se informan aparte.
# Con -BrutoFile (exportación de "Transacciones - Detalle" por cuenta y cuit, sin transferencias) agrega
# el ticket promedio por grupo calculado con el importe bruto, cruzado por CUIT.
param([string]$ExportFile, [string]$OutJson, [string]$BrutoFile)

. (Join-Path $PSScriptRoot 'pareto_comun.ps1')

$todas = @(Read-DetallePareto $ExportFile)
$drog = @($todas | Where-Object EsDrogueria)
$farm = @($todas | Where-Object { -not $_.EsDrogueria })
$conTrx = @($farm | Where-Object { $_.Trx -gt 0 })
$totN = $conTrx.Count
$totT = ($farm | Measure-Object Trx -Sum).Sum
$totI = ($farm | Measure-Object ImporteNeto -Sum).Sum

$cumN = 0; $cumT = 0
$grupos = foreach ($g in $GruposPareto) {
  $lista = @($farm | Where-Object Grupo -eq $g.key)
  $act = @($lista | Where-Object { $_.Trx -gt 0 })
  $t = ($lista | Measure-Object Trx -Sum).Sum
  $i = ($lista | Measure-Object ImporteNeto -Sum).Sum
  $cumN += $act.Count; $cumT += $t
  [pscustomobject]@{
    grupo = $g.key; farmacias_listado = $lista.Count; cuentas = $act.Count; transacciones = $t
    pct_cuentas = [math]::Round(100 * $act.Count / $totN, 2); pct_transacciones = [math]::Round(100 * $t / $totT, 2)
    trx_por_cuenta = $(if ($act.Count) { [math]::Round($t / $act.Count) } else { 0 })
    importe_neto = [math]::Round($i); pct_importe_neto = [math]::Round(100 * $i / $totI, 2)
    acum_pct_cuentas = [math]::Round(100 * $cumN / $totN, 2); acum_pct_transacciones = [math]::Round(100 * $cumT / $totT, 2)
  }
}

$sin = @($farm | Where-Object Grupo -eq 'SinTrx' | Sort-Object Trx -Descending)
$sinT = ($sin | Measure-Object Trx -Sum).Sum
$top = @($sin | Select-Object -First 20)
$rank = 0
$top20 = foreach ($o in $top) {
  $rank++
  [pscustomobject]@{ rank = $rank; nombre = $o.Nombre; cuenta = $o.Cuenta; cuit = $o.Cuit; provincia = $o.Provincia; transacciones = $o.Trx; importe_neto = [math]::Round($o.ImporteNeto) }
}

$ticket = $null
if ($BrutoFile) {
  $bruto = Read-ImporteBruto $BrutoFile
  $visto = @{}; $sinCruce = @()
  $porGrupo = @{}
  foreach ($f in $farm) {
    if ($visto.ContainsKey($f.Cuit)) { continue }
    $visto[$f.Cuit] = $true
    if (-not $bruto.ContainsKey($f.Cuit)) { $sinCruce += $f; continue }
    if (-not $porGrupo.ContainsKey($f.Grupo)) { $porGrupo[$f.Grupo] = [pscustomobject]@{ I = 0.0; Q = 0.0; N = 0 } }
    $b = $bruto[$f.Cuit]
    $porGrupo[$f.Grupo].I += $b.Importe; $porGrupo[$f.Grupo].Q += $b.Trx
    if ($b.Trx -gt 0) { $porGrupo[$f.Grupo].N++ }
  }
  $tI = 0.0; $tQ = 0.0; $tN = 0
  $filas = foreach ($g in $GruposPareto) {
    $o = $porGrupo[$g.key]
    if (-not $o) { continue }
    $tI += $o.I; $tQ += $o.Q; $tN += $o.N
    [pscustomobject]@{ grupo = $g.key; farmacias = $o.N; transacciones = $o.Q; importe_bruto = [math]::Round($o.I); ticket = $(if ($o.Q) { [math]::Round($o.I / $o.Q) } else { $null }) }
  }
  $ticket = [pscustomobject]@{
    grupos = @($filas)
    total = [pscustomobject]@{ farmacias = $tN; transacciones = $tQ; importe_bruto = [math]::Round($tI); ticket = [math]::Round($tI / $tQ) }
    sin_cruce = [pscustomobject]@{ farmacias = $sinCruce.Count; transacciones_pareto = ($sinCruce | Measure-Object Trx -Sum).Sum }
  }
}

[pscustomobject]@{
  ticket_bruto = $ticket
  total = [pscustomobject]@{
    cuentas_con_trx = $totN; farmacias_listado = $farm.Count; transacciones = $totT; trx_por_cuenta = [math]::Round($totT / $totN)
    importe_neto = [math]::Round($totI)
  }
  droguerias_excluidas = [pscustomobject]@{ cuentas = $drog.Count; transacciones = ($drog | Measure-Object Trx -Sum).Sum; importe_neto = [math]::Round(($drog | Measure-Object ImporteNeto -Sum).Sum) }
  grupos = @($grupos)
  sin_trx = [pscustomobject]@{
    farmacias_listado = $sin.Count; sin_transacciones = @($sin | Where-Object { $_.Trx -le 0 }).Count
    top20_transacciones = ($top | Measure-Object Trx -Sum).Sum
    top20_pct = [math]::Round(100 * ($top | Measure-Object Trx -Sum).Sum / $sinT, 1)
    top100_pct = [math]::Round(100 * ($sin | Select-Object -First 100 | Measure-Object Trx -Sum).Sum / $sinT, 1)
    top20 = @($top20)
  }
} | ConvertTo-Json -Depth 5 | Set-Content $OutJson -Encoding UTF8
Get-Content $OutJson -Raw -Encoding UTF8
