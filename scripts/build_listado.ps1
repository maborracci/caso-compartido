# Arma el Excel de farmacias por grupo Pareto a partir de la exportación de "Detalle Pareto".
# Una hoja de resumen, una con todas las farmacias, una por grupo y otra con las droguerías excluidas.
# Con -ListadoAnterior (el Excel del corte anterior) agrega la hoja "Prioridad de contacto" para el equipo Growth,
# con las transacciones de cada farmacia desde el corte anterior y los cambios de grupo.
param([string]$ExportFile, [string]$OutFile, [string]$Periodo, [string]$ListadoAnterior)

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

# Prioridad de contacto. Una farmacia queda en el primer criterio que cumple:
#   1. Cuenta clave en riesgo: estaba en G1/G2 y bajó de grupo, o sigue en G1/G2 sin transacciones desde el corte anterior.
#   2. Reactivación: Sin trx que volvió a operar, o entre las 100 de Sin trx con más transacciones históricas.
#   3. Potencial de subir: las 20 de G3 con más transacciones desde el corte anterior (sin corte anterior, las 20 con más transacciones).
#   4. Nunca operó: aprobada sin ninguna transacción.
$orden = @{ G1 = 1; G2 = 2; G3 = 3; G4 = 4; G5 = 5; SinTrx = 6 }
$nombreGrupo = @{}; foreach ($g in $GruposPareto) { $nombreGrupo[$g.key] = $g.nombre }
$ant = $null
if ($ListadoAnterior) { $ant = Read-ListadoPareto $ListadoAnterior }
$farm = @($todas | Where-Object { -not $_.EsDrogueria })
$semana = @{}
foreach ($f in $farm) { if ($ant -and $ant.ContainsKey($f.Cuenta)) { $semana[$f.Cuenta] = $f.Trx - $ant[$f.Cuenta].Trx } }
$topSin = @{}; $i = 0
foreach ($f in ($farm | Where-Object { $_.Grupo -eq 'SinTrx' -and $_.Trx -gt 0 } | Sort-Object Trx -Descending | Select-Object -First 100)) { $i++; $topSin[$f.Cuenta] = $i }
$g3 = @($farm | Where-Object Grupo -eq 'G3')
$g3 = $(if ($ant) { $g3 | Sort-Object { $semana[$_.Cuenta] } -Descending } else { $g3 | Sort-Object Trx -Descending })
$topG3 = @{}; foreach ($f in ($g3 | Select-Object -First 20)) { $topG3[$f.Cuenta] = $true }
$prioridad = foreach ($f in $farm) {
  $p = $(if ($ant) { $ant[$f.Cuenta] } else { $null })
  $sem = $semana[$f.Cuenta]
  $n = $null; $motivo = $null; $accion = $null
  if ($p -and $p.Grupo -in 'G1', 'G2' -and $orden[$f.Grupo] -gt $orden[$p.Grupo]) {
    $n = 1; $motivo = "Cuenta clave que bajó de $($p.Grupo) a $($f.Grupo)"; $accion = 'Llamar esta semana: entender la caída y ofrecer acompañamiento'
  } elseif ($p -and $f.Grupo -in 'G1', 'G2' -and $sem -le 0) {
    $n = 1; $motivo = 'Cuenta clave sin transacciones desde el corte anterior'; $accion = 'Llamar esta semana: entender la caída y ofrecer acompañamiento'
  } elseif ($f.Grupo -eq 'SinTrx' -and $sem -gt 0) {
    $n = 2; $motivo = 'Sin trx que volvió a operar'; $accion = 'Confirmar la reactivación y acompañar las primeras semanas'
  } elseif ($topSin.ContainsKey($f.Cuenta)) {
    $n = 2; $motivo = "Sin trx, puesto $($topSin[$f.Cuenta]) por transacciones históricas"; $accion = ($GruposPareto | Where-Object key -eq 'SinTrx').accion
  } elseif ($topG3.ContainsKey($f.Cuenta)) {
    $n = 3; $motivo = $(if ($ant) { 'G3 con más transacciones desde el corte anterior' } else { 'G3 con más transacciones' }); $accion = 'Ofrecer beneficios por volumen para pasar a G2'
  } elseif ($f.Trx -le 0) {
    $n = 4; $motivo = 'Aprobada que nunca operó'; $accion = $AccionSinUso
  }
  if ($n) {
    [pscustomobject]@{
      Prioridad = $n; Motivo = $motivo; Grupo = $nombreGrupo[$f.Grupo]; GrupoAnterior = $(if ($p) { $nombreGrupo[$p.Grupo] } else { '' })
      Cuenta = $f.Cuenta; Cuit = $f.Cuit; Nombre = $f.Nombre; Provincia = $f.Provincia; Trx = $f.Trx
      Semana = $(if ($null -ne $sem) { $sem } else { '' }); Accion = $accion
    }
  }
}
$prioridad = @($prioridad | Sort-Object Prioridad, @{ Expression = 'Trx'; Descending = $true }, Nombre)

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

  # Prioridad de contacto (para Growth), justo después del resumen
  $pr = $out.Worksheets.Add([Type]::Missing, $s); $pr.Name = 'Prioridad de contacto'
  $pr.Range('A1').Value2 = 'Prioridad de contacto para Growth'
  $pr.Range('A1').Font.Bold = $true; $pr.Range('A1').Font.Size = 14
  $pr.Range('A2').Value2 = "$fuente Prioridad 1: cuentas clave (G1/G2) que bajaron de grupo o no operaron desde el corte anterior. 2: Sin trx que volvieron a operar y las 100 Sin trx con más transacciones históricas. 3: las 20 de G3 con más transacciones en la semana. 4: aprobadas que nunca operaron."
  $pr.Range('A2').Font.Italic = $true
  if (-not $ant) { $pr.Range('A3').Value2 = 'Sin corte anterior para comparar: la prioridad 1 queda vacía y la columna de la semana sin datos.' }
  $ph = @('Prioridad', 'Motivo', 'Grupo actual', 'Grupo en el corte anterior', 'N° cuenta', 'CUIT', 'Farmacia', 'Provincia', 'Transacciones acumuladas', 'Transacciones desde el corte anterior', 'Acción sugerida', 'Responsable', 'Estado', 'Notas')
  $pa = New-Object 'object[,]' ($prioridad.Count + 1), $ph.Count
  for ($c = 0; $c -lt $ph.Count; $c++) { $pa[0, $c] = $ph[$c] }
  for ($r = 0; $r -lt $prioridad.Count; $r++) {
    $o = $prioridad[$r]
    $v = @($o.Prioridad, $o.Motivo, $o.Grupo, $o.GrupoAnterior, $o.Cuenta, $o.Cuit, $o.Nombre, $o.Provincia, $o.Trx, $o.Semana, $o.Accion, '', '', '')
    for ($c = 0; $c -lt $ph.Count; $c++) { $pa[($r + 1), $c] = $v[$c] }
  }
  (Rg $pr 'E5' ($prioridad.Count) (2)).NumberFormat = '@'
  $prg = (Rg $pr 'A4' ($prioridad.Count + 1) ($ph.Count))
  $prg.Value2 = $pa
  ($pr.ListObjects.Add(1, $prg, $null, 1)).TableStyle = 'TableStyleMedium2'
  (Rg $pr 'I5' ($prioridad.Count) (2)).NumberFormatLocal = '#.##0'
  (Rg $pr 'A4' (1) ($ph.Count)).WrapText = $true
  [void]$pr.Columns.Item('A:J').AutoFit()
  $pr.Columns.Item('B').ColumnWidth = 45
  $pr.Columns.Item('I:J').ColumnWidth = 16
  $pr.Columns.Item('K').ColumnWidth = 55
  $pr.Columns.Item('L:M').ColumnWidth = 16
  $pr.Columns.Item('N').ColumnWidth = 40
  $pr.Activate(); $x.ActiveWindow.SplitRow = 4; $x.ActiveWindow.SplitColumn = 0; $x.ActiveWindow.FreezePanes = $true

  # Todas + una hoja por grupo
  $all = $out.Worksheets.Add([Type]::Missing, $pr); $all.Name = 'Todas'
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
  'Prioridad de contacto: ' + (($prioridad | Group-Object Prioridad | ForEach-Object { "P$($_.Name) = $($_.Count)" }) -join ', ')
}
finally {
  $x.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
}
