<#
  Lee el Excel de BHUB "cuentas_sin_imei_AAAA-MM-DD.xlsx" (hoja "Sin IMEI", con Información Operaciones y Categoría)
  y arma sin_imei.csv para el reporte (Aprobadas y pendientes de configuración).
  - Saca las cuentas "No considerar" y Antigua Farmacia Pinal (15498).
  - Si una cuenta viene "Sin información", usa la nota fija de notas_operaciones.csv.
  - La droguería la agrega armar_datos.ps1 (cruce con el CRM).
  Uso: .\leer_bhub.ps1 -Excel <xlsx> -Salida <carpeta>\sin_imei.csv -Notas <repo>\informes\mapa-farmacias\notas_operaciones.csv
#>
param([Parameter(Mandatory)][string]$Excel, [Parameter(Mandatory)][string]$Salida, [string]$Notas)
. "$PSScriptRoot\comun.ps1"
$grupos = @('Demora esperada (0-7 días)','Demora mayor a 7 días (revisar)','Droguería sin pasar IMEIs','Reasignación por cambio de razón social','Otros casos puntuales','No considerar')
$excluir = @('15498')   # Antigua Farmacia Pinal: aprobada por error, sigue en alta
$notasFijas = @{}; if ($Notas -and (Test-Path $Notas)) { Import-Csv $Notas -Encoding UTF8 | ForEach-Object { $notasFijas[$_.numero_cuenta] = $_.info_operaciones } }
$xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($Excel, 0, $true)
  $ws = $null; foreach ($h in $wb.Worksheets) { if ($h.Name -match 'Sin IMEI') { $ws = $h } }; if (-not $ws) { $ws = $wb.Worksheets.Item(2) }
  $n = $ws.UsedRange.Rows.Count; $c = $ws.UsedRange.Columns.Count
  $hdr = (1..$c | ForEach-Object { $ws.Cells.Item(1, $_).Text.Trim() })
  $rows = for ($r = 2; $r -le $n; $r++) { , (1..$c | ForEach-Object { $ws.Cells.Item($r, $_).Text.Trim() }) }
  $resumen = @{}; $res = $wb.Worksheets.Item(1); for ($r = 1; $r -le 15; $r++) { $k = $res.Cells.Item($r, 1).Text; if ($k) { $resumen[$k] = $res.Cells.Item($r, 2).Text } }
  $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
function Col([string]$patron) { for ($i = 0; $i -lt $hdr.Count; $i++) { if ($hdr[$i] -match $patron) { return $i } }; -1 }
$iCta = Col '^N° cuenta'; $iRs = Col '^Raz'; $iCuit = Col '^CUIT'; $iFecha = Col '^Fecha alta'; $iDias = Col '^D[ií]as'; $iNueva = Col '^Nueva vs'; $iInfo = Col '^Informaci'; $iCat = Col '^(Categor|Agrupaci)'
if ($iCta -lt 0 -or $iCuit -lt 0 -or $iFecha -lt 0) { throw "El Excel de BHUB no tiene las columnas esperadas: $($hdr -join ' | ')" }
$corte = [datetime]($resumen['Fecha de corte'])
$lines = @('numero_cuenta,razon_social,cuit,fecha_alta,motivo,antiguedad_alta,info_operaciones,agrupacion,nueva_vs_anterior'); $fuera = @()
foreach ($p in $rows) {
  if (-not $p[$iCta]) { continue }
  $a = if ($iInfo -ge 0) { $p[$iInfo] } else { '' }; $b = if ($iCat -ge 0) { $p[$iCat] } else { '' }
  # Operaciones a veces carga la categoría en la columna de información y al revés
  if ($grupos -contains $b) { $g = $b; $info = $a } elseif ($grupos -contains $a) { $g = $a; $info = $b } else { $g = 'Sin información de Operaciones'; $info = "$a $b".Trim() }
  if ($g -eq 'No considerar' -or $excluir -contains $p[$iCta]) { $fuera += "$($p[$iCta]) $($p[$iRs])"; continue }
  $info = $info -replace 'sarzon social', 'razón social'
  if (-not $info -or $info -match '^Sin informaci') { $info = if ($notasFijas.ContainsKey($p[$iCta])) { $notasFijas[$p[$iCta]] } else { 'Sin información de Operaciones' } }
  else { $info = $info.Substring(0, 1).ToUpper() + $info.Substring(1) }
  $f = [datetime]$p[$iFecha]; $dd = if ($iDias -ge 0 -and $p[$iDias] -match '^\d+$') { [int]$p[$iDias] } else { ($corte - $f).Days }
  $bk = if ($dd -le 7) { '0-7 días' } elseif ($dd -le 30) { '8-30 días' } elseif ($dd -le 90) { '31-90 días' } else { 'Más de 90 días' }
  $nueva = if ($iNueva -ge 0 -and $p[$iNueva] -eq 'Sí') { 'Sí' } else { 'No' }
  $lines += ((Q $p[$iCta]), (Q $p[$iRs]), (Q $p[$iCuit]), $f.ToString('yyyy-MM-dd'), 'Sin POS asignado', (Q $bk), (Q $info), (Q $g), $nueva) -join ','
}
EscribirCsv $Salida $lines
"Corte BHUB: $($corte.ToString('dd/MM/yyyy')) | cuentas: $($lines.Count - 1) | fuera de análisis: $($fuera -join '; ')"
Import-Csv $Salida -Encoding UTF8 | Group-Object agrupacion | ForEach-Object { "  {0,3} {1}" -f $_.Count, $_.Name }
