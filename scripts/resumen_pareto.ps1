# Lee las 6 exportaciones de "Detalle pareto" (G1..G5, SinTrx) y escribe un JSON con
# los KPIs por grupo, la curva acumulada y el top 20 de reactivación de "Sin trx".
param([string]$ExportDir, [string]$OutJson)

$keys = 'G1', 'G2', 'G3', 'G4', 'G5', 'SinTrx'
$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
$all = @()
try {
  foreach ($k in $keys) {
    $wb = $x.Workbooks.Open((Join-Path $ExportDir "$k.xlsx"), 0, $true)
    $a = $wb.Worksheets.Item(1).UsedRange.Value2
    $n = $a.GetLength(0)
    for ($r = 2; $r -le $n; $r++) {
      $acct = [string]$a.GetValue($r, 1)
      if ($acct -notmatch '^\d+$') { continue }
      $trx = $a.GetValue($r, 4); $imp = $a.GetValue($r, 5); $sal = $a.GetValue($r, 6)
      $all += [pscustomobject]@{
        Grupo = $k; Cuenta = $acct; Cuit = [string]$a.GetValue($r, 2); Nombre = [string]$a.GetValue($r, 3)
        Trx = $(if ($trx -is [double]) { $trx } else { 0 }); Importe = $(if ($imp -is [double]) { $imp } else { 0 })
        Saldo = $(if ($sal -is [double]) { $sal } else { $null }); PagoMas = [string]$a.GetValue($r, 7)
      }
    }
    $wb.Close($false)
  }
}
finally {
  $x.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
}

$act = @($all | Where-Object { $_.Trx -gt 0 })
$totN = $act.Count
$totT = ($all | Measure-Object Trx -Sum).Sum
$totI = ($all | Measure-Object Importe -Sum).Sum
$cumN = 0; $cumI = 0
$grupos = foreach ($k in $keys) {
  $g = @($act | Where-Object Grupo -eq $k)
  $t = ($g | Measure-Object Trx -Sum).Sum
  $i = ($g | Measure-Object Importe -Sum).Sum
  $cumN += $g.Count; $cumI += $i
  [pscustomobject]@{
    grupo = $k; cuentas = $g.Count; transacciones = $t; importe = [math]::Round($i)
    pct_cuentas = [math]::Round(100 * $g.Count / $totN, 2); pct_importe = [math]::Round(100 * $i / $totI, 2)
    trx_por_cuenta = [math]::Round($t / $g.Count); importe_por_cuenta = [math]::Round($i / $g.Count)
    ticket = [math]::Round($i / $t)
    acum_pct_cuentas = [math]::Round(100 * $cumN / $totN, 2); acum_pct_importe = [math]::Round(100 * $cumI / $totI, 2)
  }
}

$sin = @($all | Where-Object Grupo -eq 'SinTrx' | Sort-Object Importe -Descending)
$sinI = ($sin | Measure-Object Importe -Sum).Sum
$top = @($sin | Select-Object -First 20)
$rank = 0
$top20 = foreach ($o in $top) {
  $rank++
  $p = $o.PagoMas
  if ($p) { $p = $p.Substring(0, 1) + $p.Substring(1).ToLower().Replace('electronico', 'electrónico').Replace(' qr', ' QR') }
  [pscustomobject]@{
    rank = $rank; nombre = $o.Nombre; cuenta = $o.Cuenta; cuit = $o.Cuit; transacciones = $o.Trx
    importe = [math]::Round($o.Importe); saldo = $(if ($null -ne $o.Saldo) { [math]::Round($o.Saldo) } else { $null }); pago_mas_usado = $p
  }
}

$res = [pscustomobject]@{
  total = [pscustomobject]@{
    cuentas_con_trx = $totN; filas_listado = $all.Count; transacciones = $totT; importe = [math]::Round($totI)
    trx_por_cuenta = [math]::Round($totT / $totN); importe_por_cuenta = [math]::Round($totI / $totN); ticket = [math]::Round($totI / $totT)
  }
  grupos = @($grupos)
  sin_trx = [pscustomobject]@{
    filas_listado = $sin.Count; sin_transacciones_en_periodo = @($sin | Where-Object Trx -eq 0).Count
    top20_importe = [math]::Round(($top | Measure-Object Importe -Sum).Sum)
    top20_pct = [math]::Round(100 * ($top | Measure-Object Importe -Sum).Sum / $sinI, 1)
    top100_pct = [math]::Round(100 * ($sin | Select-Object -First 100 | Measure-Object Importe -Sum).Sum / $sinI, 1)
    top20 = @($top20)
  }
}
$res | ConvertTo-Json -Depth 5 | Set-Content $OutJson -Encoding UTF8
Get-Content $OutJson -Raw -Encoding UTF8
