<#
  Revisa los datos armados y escribe las alertas de inconsistencias de la semana en
  informes\mapa-farmacias\alertas\alertas_<corte>.md (y las muestra en pantalla).
  Uso: .\alertas.ps1 -Repo <repo> -Datos <datos\2026-12-01> -Corte 2026-12-01 [-Anterior <datos\2026-11-24>] [-ExcelObservados <xlsx de legajos «Observado cuenta básica»>]
#>
param([Parameter(Mandatory)][string]$Repo, [Parameter(Mandatory)][string]$Datos, [Parameter(Mandatory)][datetime]$Corte, [string]$Anterior, [string]$ExcelObservados)
. "$PSScriptRoot\comun.ps1"
$corteTxt = $Corte.ToString('yyyy-MM-dd')
$out = New-Object System.Collections.ArrayList
function Sec($titulo, $items, $nota) {
  $items = @($items | Where-Object { $_ })
  [void]$out.Add("## $titulo ($(@($items).Count))"); if ($nota) { [void]$out.Add($nota) }
  if (@($items).Count) { foreach ($i in $items) { [void]$out.Add("- $i") } } else { [void]$out.Add('- Sin casos.') }
  [void]$out.Add('')
}
$crm = CargarCrm (Join-Path $Datos 'crm_lead.txt')
$alta = Import-Csv (Join-Path $Datos 'en_alta.csv') -Encoding UTF8
$growth = @{}; foreach ($g in 'por_activar', 'en_uso', 'sin_uso') { $growth[$g] = @(Import-Csv (Join-Path $Datos "$g.csv") -Encoding UTF8) }
$si = Import-Csv (Join-Path $Datos 'sin_imei.csv') -Encoding UTF8

# 1. En alta y pendientes de firma sin CUIT o sin droguería (deberían tenerla: ya firmaron o están por firmar)
$x = $alta | Where-Object { $_.subgrupo -ne 'Anterior a firma' -and (-not $_.cuit -or (SinDrog $_.drogueria_nodo)) } | ForEach-Object { "$($_.subgrupo): $($_.nombre) | CUIT '$($_.cuit)' | $($_.drogueria_nodo)" }
Sec 'Pendiente de firma, Observado y Envío datos complementarios sin CUIT o sin droguería' $x 'En estas etapas la droguería nodo ya tiene que estar cargada. Pedir el dato o agregarlo a correcciones_crm.csv.'

# 2. Anterior a firma sin droguería (esperable, informativo)
$af = @($alta | Where-Object { $_.subgrupo -eq 'Anterior a firma' }); $afs = @($af | Where-Object { SinDrog $_.drogueria_nodo })
[void]$out.Add("## Anterior a firma sin droguería: $($afs.Count) de $($af.Count) (esperable en esta etapa, solo informativo)"); [void]$out.Add('')

# 3. Por activar / En uso / Sin uso sin CUIT o sin droguería (casos en rojo del reporte)
$x = foreach ($g in $growth.Keys) { $growth[$g] | Where-Object { -not $_.cuit -or (SinDrog $_.drogueria_nodo) } | ForEach-Object { "${g}: $($_.nombre) | CUIT '$($_.cuit)' | $($_.drogueria_nodo)" } }
Sec 'Por activar, En uso y Sin uso sin CUIT o sin droguería (filas en rojo)' $x

# 4. Aprobadas sin IMEI que requieren acción
$x = $si | Where-Object { $_.agrupacion -in @('Demora mayor a 7 días (revisar)', 'Sin información de Operaciones') -or ($_.agrupacion -like 'Demora esperada*' -and $_.antiguedad_alta -ne '0-7 días') } | ForEach-Object { "$($_.numero_cuenta) $($_.razon_social) | $($_.antiguedad_alta) | $($_.agrupacion) | $($_.info_operaciones) | $($_.drogueria_nodo)" }
Sec 'Aprobadas sin IMEI a revisar (más de 7 días o sin información de Operaciones)' $x
$x = $si | Where-Object { SinDrog $_.drogueria_nodo } | ForEach-Object { "$($_.numero_cuenta) $($_.razon_social) | CUIT $($_.cuit) | $($_.drogueria_nodo)" }
Sec 'Aprobadas sin IMEI sin droguería' $x

# 5. Etapa distinta entre Power BI y el CRM (por CUIT)
$aprob = '^(Cuenta Aprobada|Aprobado|Envío Datos Rendimiento)'
$x = foreach ($r in ($alta | Where-Object { $_.cuit })) {
  $c = @($crm.porCuit[$r.cuit]); if (-not $c.Count) { continue }
  $et = @($c | ForEach-Object { $_.etapa } | Sort-Object -Unique)
  if ($et | Where-Object { $_ -match $aprob }) { if (-not ($et | Where-Object { $_ -like 'Alta en proceso*' -or $_ -like 'Envío Datos Complementarios' })) { "$($r.subgrupo) en Power BI, pero en el CRM: $($et -join ' / ') -> $($r.nombre) ($($r.cuit))" } }
  elseif ($et -contains 'Pre leads y MQL' -and $et.Count -eq 1) { "$($r.subgrupo) en Power BI, pero en el CRM es un prelead -> $($r.nombre) ($($r.cuit))" }
}
Sec 'Etapa distinta entre Power BI y el CRM' $x 'Puede ser un registro mal cargado o un CUIT mal cruzado por nombre.'

# 6. Mismo CUIT en dos estados del embudo a la vez
$est = @{}
foreach ($r in ($alta | Where-Object { $_.cuit })) { $e = if ($r.subgrupo -in 'Anterior a firma', 'Pendiente de firma') { 'nuevas' } else { 'en_alta' }; if (-not $est.ContainsKey($r.cuit)) { $est[$r.cuit] = @{} }; $est[$r.cuit][$e] = $r.nombre }
foreach ($g in $growth.Keys) { foreach ($r in ($growth[$g] | Where-Object { $_.cuit })) { if (-not $est.ContainsKey($r.cuit)) { $est[$r.cuit] = @{} }; $est[$r.cuit][$g] = $r.nombre } }
$x = foreach ($k in $est.Keys) { if ($est[$k].Count -gt 1) { "$k -> " + (($est[$k].GetEnumerator() | ForEach-Object { "$($_.Key): $($_.Value)" }) -join ' | ') } }
Sec 'Mismo CUIT en más de un estado' $x 'Sucursales de una misma razón social pueden explicarlo; si no, hay un CUIT mal asignado.'

# 7. Observados: Power BI vs Excel de legajos «Observado cuenta básica»
if ($ExcelObservados -and (Test-Path $ExcelObservados)) {
  $obs = @()
  if ($ExcelObservados -like '*.csv') { $sep = if ((Get-Content $ExcelObservados -TotalCount 1 -Encoding UTF8) -match ';') { ';' } else { ',' }; $obs = Import-Csv $ExcelObservados -Delimiter $sep -Encoding UTF8 | ForEach-Object { ($_.'CUIT/CUIL' -replace '\D', '') } }
  else {
    $xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
    try { $wb = $xl.Workbooks.Open($ExcelObservados, 0, $true); $ws = $wb.Worksheets.Item(1); $n = $ws.UsedRange.Rows.Count; $c = $ws.UsedRange.Columns.Count
      $ic = (1..$c | Where-Object { $ws.Cells.Item(1, $_).Text -match 'CUIT' } | Select-Object -First 1)
      $obs = for ($r = 2; $r -le $n; $r++) { ($ws.Cells.Item($r, $ic).Text -replace '\D', '') }; $wb.Close($false) }
    finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
  }
  $obs = @($obs | Where-Object { $_ } | Sort-Object -Unique)
  $ob = @($alta | Where-Object { $_.subgrupo -eq 'Observado' })
  $x = @(); $x += $obs | Where-Object { $ob.cuit -notcontains $_ } | ForEach-Object { $c = @($crm.porCuit[$_]); "En el Excel de legajos y no en Observado de Power BI: $_ $(if ($c.Count) { '(' + $c[0].nombre + ', ' + $c[0].etapa + ')' } else { '(no está en el CRM)' })" }
  $x += $ob | Where-Object { $_.cuit -and $obs -notcontains $_.cuit } | ForEach-Object { "En Observado de Power BI y no en el Excel de legajos: $($_.nombre) ($($_.cuit))" }
  Sec "Observados: Power BI ($($ob.Count)) vs Excel de legajos ($($obs.Count))" $x
}

# 8. Posibles cambios de nombre (salida y entrada con nombres parecidos)
$mf = Get-ChildItem (Join-Path $Repo 'informes\mapa-farmacias\movimientos') -Filter "*_a_${corteTxt}_movimientos.csv" -ErrorAction SilentlyContinue | Select-Object -First 1
if ($mf) {
  $mv = Import-Csv $mf.FullName -Encoding UTF8
  $sal = @($mv | Where-Object { $_.tipo -eq 'salida' -and $_.desde_hacia -eq 'fuera_del_reporte' }); $ent = @($mv | Where-Object { $_.tipo -eq 'entrada' -and $_.desde_hacia -eq 'fuera_del_reporte' })
  $x = foreach ($s in $sal) { foreach ($e in $ent) { if ($s.estado -eq $e.estado -and $s.clave -and $e.clave -and $s.clave -ne $e.clave) { $ts = $s.clave -split ' '; $te = $e.clave -split ' '; $com = @($ts | Where-Object { $te -contains $_ }); if ($com.Count -and ($com.Count -eq $ts.Count -or $com.Count -eq $te.Count)) { "$($s.estado): «$($s.clave)» salió y «$($e.clave)» entró" } } } }
  Sec 'Posibles cambios de nombre en el CRM (cuentan como salida + entrada)' $x
}

# 9. Cambios de estructura en Power BI (columnas) - los detecta la extracción; dejar constancia si hubo
$hdr = "# Alertas Mapa de Farmacias — corte $($Corte.ToString('dd/MM/yyyy'))`n`nGeneradas por la skill mapa-farmacias-semanal. Cada alerta es un caso a revisar con el owner del estado.`n"
$f = Join-Path $Repo "informes\mapa-farmacias\alertas\alertas_$corteTxt.md"
New-Item -ItemType Directory -Force (Split-Path $f) | Out-Null
[IO.File]::WriteAllText($f, $hdr + "`n" + ($out -join "`n"), $script:enc)
$out | Where-Object { $_ -like '## *' }
"Detalle: $f"
