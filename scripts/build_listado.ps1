# Arma el Excel de farmacias por grupo Pareto a partir de la exportación de "Detalle Pareto".
# Una hoja de resumen, una con todas las farmacias, una por grupo y otra con las droguerías excluidas.
param([string]$ExportFile, [string]$OutFile, [string]$Periodo)

. (Join-Path $PSScriptRoot 'pareto_comun.ps1')

function Rg($sheet, $a1, $h, $w) {
  $start = $sheet.Range($a1)
  $r = $start.Row; $c = $start.Column
  Write-Output -NoEnumerate $sheet.Range($sheet.Cells.Item($r, $c), $sheet.Cells.Item($r + $h - 1, $c + $w - 1))
}

$fuente = "Fuente: Power BI, reporte Farmapay, página Detalle Pareto. Farmacias aprobadas. $Periodo."
$todas = @(Read-DetallePareto $ExportFile)
$drog = @($todas | Where-Object EsDrogueria)
$rows = New-Object System.Collections.ArrayList
$summary = @()
foreach ($g in $GruposPareto) {
  $grp = @($todas | Where-Object { -not $_.EsDrogueria -and $_.Grupo -eq $g.key } | Sort-Object -Property @{ Expression = 'Trx'; Descending = $true }, Nombre)
  $i = 0
  foreach ($o in $grp) {
    $i++
    [void]$rows.Add([pscustomobject]@{
      Grupo = $g.nombre; Cuenta = $o.Cuenta; Cuit = $o.Cuit; Nombre = $o.Nombre; Provincia = $o.Provincia; Ranking = $i
      Trx = $o.Trx; ImporteNeto = $o.ImporteNeto
      Accion = $(if ($g.key -eq 'SinTrx' -and $o.Trx -le 0) { $AccionSinUso } else { $g.accion })
    })
  }
  $summary += [pscustomobject]@{
    Grupo = $g.nombre; Farmacias = $grp.Count; ConTrx = @($grp | Where-Object { $_.Trx -gt 0 }).Count
    Trx = ($grp | Measure-Object Trx -Sum).Sum; ImporteNeto = ($grp | Measure-Object ImporteNeto -Sum).Sum; Accion = $g.accion
  }
}

$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
$x.ScreenUpdating = $false
try {
  $out = $x.Workbooks.Add()
  while ($out.Worksheets.Count -gt 1) { $out.Worksheets.Item($out.Worksheets.Count).Delete() }
  # PowerShell fija el tipo del setter Value2 con la primera asignación del proceso: si es un texto,
  # después falla al escribir números o matrices. Una primera escritura con una matriz lo evita.
  $warm = New-Object 'object[,]' 1, 1; $warm[0, 0] = [double]0
  $out.Worksheets.Item(1).Range('A1').Value2 = $warm
  [void]$out.Worksheets.Item(1).Range('A1').ClearContents()

  $headers = @('Grupo', 'N° cuenta', 'CUIT', 'Farmacia', 'Provincia', 'Ranking en el grupo (por transacciones)', 'Transacciones', 'Importe neto ($)', 'Acción sugerida', 'Responsable', 'Estado', 'Notas')

  function Write-List($ws, $list, $title) {
    $ws.Range('A1').Value2 = $title
    $ws.Range('A1').Font.Bold = $true
    $ws.Range('A1').Font.Size = 14
    $ws.Range('A2').Value2 = "$fuente Importe neto: cobros menos pagos a droguerías."
    $ws.Range('A2').Font.Italic = $true
    $nr = $list.Count; $nc = $headers.Count
    $arr = New-Object 'object[,]' ($nr + 1), $nc
    for ($c = 0; $c -lt $nc; $c++) { $arr[0, $c] = $headers[$c] }
    for ($r = 0; $r -lt $nr; $r++) {
      $o = $list[$r]
      $vals = @($o.Grupo, $o.Cuenta, $o.Cuit, $o.Nombre, $o.Provincia, $o.Ranking, $o.Trx, $o.ImporteNeto, $o.Accion, '', '', '')
      for ($c = 0; $c -lt $nc; $c++) { $arr[($r + 1), $c] = $vals[$c] }
    }
    (Rg $ws 'B5' ($nr) (2)).NumberFormat = '@'
    $rng = (Rg $ws 'A4' ($nr + 1) ($nc))
    $rng.Value2 = $arr
    $lo = $ws.ListObjects.Add(1, $rng, $null, 1)
    $lo.TableStyle = 'TableStyleMedium2'
    (Rg $ws 'G5' ($nr) (2)).NumberFormatLocal = '#.##0'
    (Rg $ws 'A4' (1) ($nc)).WrapText = $true
    [void]$ws.Columns.Item('A:H').AutoFit()
    $ws.Columns.Item('F').ColumnWidth = 16
    $ws.Columns.Item('I').ColumnWidth = 60
    $ws.Columns.Item('J:K').ColumnWidth = 16
    $ws.Columns.Item('L').ColumnWidth = 40
    $ws.Activate(); $x.ActiveWindow.SplitRow = 4; $x.ActiveWindow.SplitColumn = 0; $x.ActiveWindow.FreezePanes = $true
  }

  # Resumen
  $s = $out.Worksheets.Item(1); $s.Name = 'Resumen'
  $s.Range('A1').Value2 = 'Farmacias por grupo Pareto: acciones sugeridas'
  $s.Range('A1').Font.Bold = $true; $s.Range('A1').Font.Size = 14
  $s.Range('A2').Value2 = $fuente
  $s.Range('A2').Font.Italic = $true
  $sh = @('Grupo', 'Farmacias en la lista', 'Con transacciones', 'Transacciones', '% de transacciones', 'Importe neto ($)', 'Acción sugerida')
  $totTrx = ($summary | Measure-Object Trx -Sum).Sum
  $sa = New-Object 'object[,]' ($summary.Count + 2), $sh.Count
  for ($c = 0; $c -lt $sh.Count; $c++) { $sa[0, $c] = $sh[$c] }
  for ($r = 0; $r -lt $summary.Count; $r++) {
    $o = $summary[$r]
    $v = @($o.Grupo, $o.Farmacias, $o.ConTrx, $o.Trx, ($o.Trx / $totTrx), $o.ImporteNeto, $o.Accion)
    for ($c = 0; $c -lt $sh.Count; $c++) { $sa[($r + 1), $c] = $v[$c] }
  }
  $last = $summary.Count + 1
  $sa[$last, 0] = 'Total'
  $sa[$last, 1] = ($summary | Measure-Object Farmacias -Sum).Sum
  $sa[$last, 2] = ($summary | Measure-Object ConTrx -Sum).Sum
  $sa[$last, 3] = $totTrx
  $sa[$last, 4] = 1
  $sa[$last, 5] = ($summary | Measure-Object ImporteNeto -Sum).Sum
  $sr = (Rg $s 'A4' ($summary.Count + 2) ($sh.Count))
  $sr.Value2 = $sa
  (Rg $s 'A4' (1) ($sh.Count)).Font.Bold = $true
  (Rg $s 'A4' (1) ($sh.Count)).Interior.Color = 12611584
  (Rg $s 'A4' (1) ($sh.Count)).Font.Color = 16777215
  (Rg $s 'A4' (1) ($sh.Count)).WrapText = $true
  (Rg $s "A$($last + 4)" 1 ($sh.Count)).Font.Bold = $true
  (Rg $s 'B5' ($last) (3)).NumberFormatLocal = '#.##0'
  (Rg $s 'E5' ($last) (1)).NumberFormatLocal = '0,0%'
  (Rg $s 'F5' ($last) (1)).NumberFormatLocal = '#.##0'
  [void]$s.Columns.Item('A:F').AutoFit()
  $s.Columns.Item('B:E').ColumnWidth = 16
  $s.Columns.Item('G').ColumnWidth = 85
  (Rg $s 'A4' ($summary.Count + 2) ($sh.Count)).Borders.LineStyle = 1
  $s.Range("A$($last + 6)").Value2 = "Se excluyen $($drog.Count) droguerías (hoja 'Droguerías excluidas'). El importe neto descuenta los pagos a droguerías, así que no mide el volumen cobrado. Las columnas Responsable, Estado y Notas de cada hoja quedan para completar."

  # Todas + una hoja por grupo
  $all = $out.Worksheets.Add([Type]::Missing, $s); $all.Name = 'Todas'
  Write-List $all $rows 'Todas las farmacias aprobadas por grupo Pareto'
  $prev = $all
  foreach ($g in $GruposPareto) {
    $list = @($rows | Where-Object { $_.Grupo -eq $g.nombre })
    $ws = $out.Worksheets.Add([Type]::Missing, $prev); $ws.Name = $g.nombre.Replace('%', '').Replace('(', '').Replace(')', '').Trim()
    Write-List $ws $list "Farmacias $($g.nombre)"
    $prev = $ws
  }

  # Droguerías excluidas
  $d = $out.Worksheets.Add([Type]::Missing, $prev); $d.Name = 'Droguerías excluidas'
  $d.Range('A1').Value2 = 'Droguerías excluidas de los indicadores'
  $d.Range('A1').Font.Bold = $true; $d.Range('A1').Font.Size = 14
  $d.Range('A2').Value2 = 'Aparecen en el reporte con estado aprobado, pero no son farmacias y su importe neto es negativo.'
  $dh = @('N° cuenta', 'CUIT', 'Nombre', 'Grupo Pareto en el reporte', 'Transacciones', 'Importe neto ($)')
  $da = New-Object 'object[,]' ($drog.Count + 1), $dh.Count
  for ($c = 0; $c -lt $dh.Count; $c++) { $da[0, $c] = $dh[$c] }
  for ($r = 0; $r -lt $drog.Count; $r++) {
    $o = $drog[$r]
    $v = @($o.Cuenta, $o.Cuit, $o.Nombre, $o.Grupo, $o.Trx, $o.ImporteNeto)
    for ($c = 0; $c -lt $dh.Count; $c++) { $da[($r + 1), $c] = $v[$c] }
  }
  if ($drog.Count) {
    (Rg $d 'A5' ($drog.Count) (2)).NumberFormat = '@'
    $dr = (Rg $d 'A4' ($drog.Count + 1) ($dh.Count))
    $dr.Value2 = $da
    ($d.ListObjects.Add(1, $dr, $null, 1)).TableStyle = 'TableStyleLight1'
    (Rg $d 'E5' ($drog.Count) (2)).NumberFormatLocal = '#.##0'
    [void]$d.Columns.Item('A:F').AutoFit()
  }

  $s.Activate()
  $out.SaveAs($OutFile, 51)
  $out.Close($false)
  $summary | Format-Table Grupo, Farmacias, ConTrx, Trx, ImporteNeto -AutoSize | Out-String -Width 200
  "Farmacias: $($rows.Count) | Droguerías excluidas: $($drog.Count)"
}
finally {
  $x.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
}
