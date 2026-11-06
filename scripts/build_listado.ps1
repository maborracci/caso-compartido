param([string]$ExportDir, [string]$OutFile, [string]$Periodo)

$groups = @(
  @{ key = 'G1';     name = 'G1 (0-20%)';    action = 'Cuenta clave: responsable asignado, seguimiento semanal y alerta si cae la actividad' },
  @{ key = 'G2';     name = 'G2 (20-40%)';   action = 'Cuenta clave: responsable asignado, seguimiento semanal y alerta si cae la actividad' },
  @{ key = 'G3';     name = 'G3 (40-60%)';   action = 'Desarrollo: revisión mensual y beneficios por volumen para pasar a G2' },
  @{ key = 'G4';     name = 'G4 (60-80%)';   action = 'Desarrollo: campañas para aumentar la frecuencia de uso' },
  @{ key = 'G5';     name = 'G5 (80-100%)';  action = 'Activación: campañas de frecuencia y capacitación en medios de cobro' },
  @{ key = 'SinTrx'; name = 'Sin trx';       action = 'Reactivación: contactar y relevar el motivo de baja (priorizar por importe histórico)' }
)
$actionNoUse = 'Sin uso en el período: validar si sigue operativa y retomar onboarding'

function Rg($sheet, $a1, $h, $w) {
  $start = $sheet.Range($a1)
  $r = $start.Row; $c = $start.Column
  Write-Output -NoEnumerate $sheet.Range($sheet.Cells.Item($r, $c), $sheet.Cells.Item($r + $h - 1, $c + $w - 1))
}
$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
$x.ScreenUpdating = $false
$rows = New-Object System.Collections.ArrayList
$summary = @()

try {
  foreach ($g in $groups) {
    $wb = $x.Workbooks.Open((Join-Path $ExportDir "$($g.key).xlsx"), 0, $true)
    $ws = $wb.Worksheets.Item(1)
    $data = $ws.UsedRange.Value2
    $n = $data.GetLength(0)
    $grp = @()
    for ($r = 2; $r -le $n; $r++) {
      $acct = $data[$r, 1]
      if ("$acct" -notmatch '^\d+$') { continue }   # skips blank and "Filtros aplicados" rows
      $trx = if ($data[$r, 4] -is [double]) { [double]$data[$r, 4] } else { 0 }
      $imp = if ($data[$r, 5] -is [double]) { [double]$data[$r, 5] } else { 0 }
      $sal = if ($data[$r, 6] -is [double]) { [double]$data[$r, 6] } else { $null }
      $grp += [pscustomobject]@{
        Grupo = $g.name; Cuenta = [int64]$acct; Cuit = [string]$data[$r, 2]; Nombre = [string]$data[$r, 3]
        Trx = $trx; Importe = $imp; Ticket = $(if ($trx -gt 0) { $imp / $trx } else { $null }); Saldo = $sal
        PagoMas = [string]$data[$r, 7]; PagoMenos = [string]$data[$r, 8]
        Accion = $(if ($g.key -eq 'SinTrx' -and $trx -eq 0) { $actionNoUse } else { $g.action })
      }
    }
    $wb.Close($false)
    $i = 0
    $grp = $grp | Sort-Object -Property @{ Expression = 'Importe'; Descending = $true }, Nombre
    foreach ($o in $grp) { $i++; $o | Add-Member Ranking $i; [void]$rows.Add($o) }
    $active = @($grp | Where-Object { $_.Trx -gt 0 })
    $summary += [pscustomobject]@{
      Grupo = $g.name; Farmacias = $grp.Count; ConTrx = $active.Count
      Trx = ($grp | Measure-Object Trx -Sum).Sum; Importe = ($grp | Measure-Object Importe -Sum).Sum; Accion = $g.action
    }
  }

  $out = $x.Workbooks.Add()
  while ($out.Worksheets.Count -gt 1) { $out.Worksheets.Item($out.Worksheets.Count).Delete() }

  $headers = @('Grupo', 'N° cuenta', 'CUIT', 'Farmacia', 'Ranking en el grupo (por importe)', 'Transacciones', 'Importe ($)', 'Ticket promedio ($)', 'Saldo promedio ($)', 'Medio de pago más usado', 'Medio de pago menos usado', 'Acción sugerida', 'Responsable', 'Estado', 'Notas')

  function Write-List($ws, $list, $title) {
    $ws.Cells.Item(1, 1).Value2 = $title
    $ws.Cells.Item(1, 1).Font.Bold = $true
    $ws.Cells.Item(1, 1).Font.Size = 14
    $ws.Cells.Item(2, 1).Value2 = "Fuente: Power BI, Dashboard analítico clusters – Farmapay, página Detalle pareto. Período $Periodo."
    $ws.Cells.Item(2, 1).Font.Italic = $true
    $nr = $list.Count; $nc = $headers.Count
    $arr = New-Object 'object[,]' ($nr + 1), $nc
    for ($c = 0; $c -lt $nc; $c++) { $arr[0, $c] = $headers[$c] }
    for ($r = 0; $r -lt $nr; $r++) {
      $o = $list[$r]
      $vals = @($o.Grupo, $o.Cuenta, $o.Cuit, $o.Nombre, $o.Ranking, $o.Trx, $o.Importe, $o.Ticket, $o.Saldo, $o.PagoMas, $o.PagoMenos, $o.Accion, '', '', '')
      for ($c = 0; $c -lt $nc; $c++) { $arr[($r + 1), $c] = $vals[$c] }
    }
    (Rg $ws 'C5' ($nr) (1)).NumberFormat = '@'
    $rng = (Rg $ws 'A4' ($nr + 1) ($nc))
    $rng.Value2 = $arr
    $lo = $ws.ListObjects.Add(1, $rng, $null, 1)
    $lo.TableStyle = 'TableStyleMedium2'
    (Rg $ws 'F5' ($nr) (1)).NumberFormatLocal = '#.##0'
    (Rg $ws 'G5' ($nr) (1)).NumberFormatLocal = '#.##0'
    (Rg $ws 'H5' ($nr) (2)).NumberFormatLocal = '#.##0'
    (Rg $ws 'A4' (1) ($nc)).WrapText = $true
    [void]$ws.Columns.Item('A:K').AutoFit()
    $ws.Columns.Item('E').ColumnWidth = 14
    $ws.Columns.Item('L').ColumnWidth = 60
    $ws.Columns.Item('M:N').ColumnWidth = 16
    $ws.Columns.Item('O').ColumnWidth = 40
    $ws.Activate(); $x.ActiveWindow.SplitRow = 4; $x.ActiveWindow.SplitColumn = 0; $x.ActiveWindow.FreezePanes = $true
  }

  # Resumen
  $s = $out.Worksheets.Item(1); $s.Name = 'Resumen'
  $s.Cells.Item(1, 1).Value2 = 'Farmacias por grupo Pareto: acciones sugeridas'
  $s.Cells.Item(1, 1).Font.Bold = $true; $s.Cells.Item(1, 1).Font.Size = 14
  $s.Cells.Item(2, 1).Value2 = "Fuente: Power BI, Dashboard analítico clusters – Farmapay, página Detalle pareto. Período $Periodo. Datos actualizados en Power BI al 2/11/2026."
  $s.Cells.Item(2, 1).Font.Italic = $true
  $sh = @('Grupo', 'Farmacias en la lista', 'Con transacciones en el período', 'Transacciones', 'Importe ($)', '% del importe', 'Acción sugerida')
  $totImp = ($summary | Measure-Object Importe -Sum).Sum
  $sa = New-Object 'object[,]' ($summary.Count + 2), $sh.Count
  for ($c = 0; $c -lt $sh.Count; $c++) { $sa[0, $c] = $sh[$c] }
  for ($r = 0; $r -lt $summary.Count; $r++) {
    $o = $summary[$r]
    $v = @($o.Grupo, $o.Farmacias, $o.ConTrx, $o.Trx, $o.Importe, ($o.Importe / $totImp), $o.Accion)
    for ($c = 0; $c -lt $sh.Count; $c++) { $sa[($r + 1), $c] = $v[$c] }
  }
  $last = $summary.Count + 1
  $sa[$last, 0] = 'Total'
  $sa[$last, 1] = ($summary | Measure-Object Farmacias -Sum).Sum
  $sa[$last, 2] = ($summary | Measure-Object ConTrx -Sum).Sum
  $sa[$last, 3] = ($summary | Measure-Object Trx -Sum).Sum
  $sa[$last, 4] = $totImp
  $sa[$last, 5] = 1
  $sr = (Rg $s 'A4' ($summary.Count + 2) ($sh.Count))
  $sr.Value2 = $sa
  (Rg $s 'A4' (1) ($sh.Count)).Font.Bold = $true
  (Rg $s 'A4' (1) ($sh.Count)).Interior.Color = 12611584
  (Rg $s 'A4' (1) ($sh.Count)).Font.Color = 16777215
  (Rg $s 'A4' (1) ($sh.Count)).WrapText = $true
  (Rg $s "A$($last + 4)" 1 ($sh.Count)).Font.Bold = $true
  (Rg $s 'B5' ($last) (3)).NumberFormatLocal = '#.##0'
  (Rg $s 'E5' ($last) (1)).NumberFormatLocal = '#.##0'
  (Rg $s 'F5' ($last) (1)).NumberFormatLocal = '0,0%'
  [void]$s.Columns.Item('A:F').AutoFit()
  $s.Columns.Item('B:D').ColumnWidth = 16
  $s.Columns.Item('G').ColumnWidth = 85
  (Rg $s 'A4' ($summary.Count + 2) ($sh.Count)).Borders.LineStyle = 1
  $s.Cells.Item($last + 6, 1).Value2 = 'En "Sin trx" la lista incluye farmacias sin transacciones en el período; tienen su propia acción sugerida. Las columnas Responsable, Estado y Notas de cada hoja quedan para completar.'

  # Todas + una hoja por grupo
  $all = $out.Worksheets.Add([Type]::Missing, $s); $all.Name = 'Todas'
  Write-List $all $rows 'Todas las farmacias por grupo Pareto'
  $prev = $all
  foreach ($g in $groups) {
    $list = @($rows | Where-Object { $_.Grupo -eq $g.name })
    $ws = $out.Worksheets.Add([Type]::Missing, $prev); $ws.Name = $g.name.Replace('%', '').Replace('(', '').Replace(')', '').Trim()
    Write-List $ws $list "Farmacias $($g.name)"
    $prev = $ws
  }
  $s.Activate()
  $out.SaveAs($OutFile, 51)
  $out.Close($false)
  $summary | Format-Table -AutoSize | Out-String -Width 250
  "Filas totales: $($rows.Count)"
}
finally {
  $x.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
}







