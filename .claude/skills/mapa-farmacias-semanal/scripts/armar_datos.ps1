<#
  Arma los CSV del reporte y la foto semanal a partir de:
    - los listados bajados de Power BI (carpeta -Extraccion: AF, PF, OB, V2, B0_30, B31_60, B61_90, B91_180, B180, V1, PA, SU, EU, N30, N7 .txt)
    - sin_imei.csv (de leer_bhub.ps1) y crm_lead.txt (de exportar_crm.ps1), ya en la carpeta -Salida
    - la carpeta de datos de la semana anterior (-Anterior), para conservar CUIT y droguería ya resueltos
    - correcciones_crm.csv (correcciones fijas del usuario, por nombre + subgrupo)
  Uso:
    .\armar_datos.ps1 -Corte 2026-12-01 -Repo <repo> -Anterior <repo>\informes\mapa-farmacias\datos\2026-11-24 `
                      -Salida <repo>\informes\mapa-farmacias\datos\2026-12-01 -MesParcial 2026-12 -AltasMesParcial 12 `
                      [-AltasMesAnterior 180]
#>
param(
  [Parameter(Mandatory)][datetime]$Corte,
  [Parameter(Mandatory)][string]$Repo,
  [Parameter(Mandatory)][string]$Anterior,
  [Parameter(Mandatory)][string]$Salida,
  [string]$Extraccion,
  [Parameter(Mandatory)][string]$MesParcial,        # 'AAAA-MM' del mes en curso
  [Parameter(Mandatory)][int]$AltasMesParcial,      # ingresos del mes en curso según Power BI · Altas
  [int]$AltasMesAnterior = -1                       # si el mes cambió: total final del mes anterior
)
. "$PSScriptRoot\comun.ps1"
if (-not $Extraccion) { $Extraccion = Join-Path $Salida 'extraccion' }
$corteTxt = $Corte.ToString('yyyy-MM-dd')
foreach ($f in 'sin_imei.csv', 'crm_lead.txt') { if (-not (Test-Path (Join-Path $Salida $f))) { throw "Falta $f en $Salida (correr leer_bhub.ps1 y exportar_crm.ps1 antes)" } }
$crm = CargarCrm (Join-Path $Salida 'crm_lead.txt')
$corrF = Join-Path $Repo 'informes\mapa-farmacias\correcciones_crm.csv'
$corr = if (Test-Path $corrF) { @(Import-Csv $corrF -Encoding UTF8) } else { @() }
$foto = New-Object System.Collections.ArrayList
function S($n) { Join-Path $Salida $n }
function A($n) { Join-Path $Anterior $n }

# ---------- Nuevas y En alta (En proceso V2) ----------
$orden = [ordered]@{ 'B0_30' = '1 · 0-30 días'; 'B31_60' = '2 · 31-60 días'; 'B61_90' = '3 · 61-90 días'; 'B91_180' = '4 · 91-180 días'; 'B180' = '5 · Más de 180 días' }
$buck = @{}
foreach ($b in $orden.Keys) { foreach ($p in (LeerPbi $Extraccion $b)) { $k = (N $p[0]) + '|' + $p[7]; if (-not $buck.ContainsKey($k)) { $buck[$k] = @{} }; $buck[$k][$orden[$b]] = [int]$buck[$k][$orden[$b]] + [int]$p[8] } }
$pByNS = @{}; $pByN = @{}
Import-Csv (A 'en_alta.csv') -Encoding UTF8 | ForEach-Object { $n = Corto $_.nombre; $pByNS["$n|$($_.subgrupo)"] = $_; if (-not $pByN.ContainsKey($n)) { $pByN[$n] = $_ } }
$alta = @(); $vistos = @{}
foreach ($g in @(@('AF', 'Anterior a firma'), @('PF', 'Pendiente de firma'), @('OB', 'Observado'))) {
  foreach ($p in (LeerPbi $Extraccion $g[0])) { $alta += [pscustomobject]@{ raw = $p; subgrupo = $g[1] }; $vistos[(N $p[0]) + '|' + $p[7]] = 1 }
}
foreach ($p in (LeerPbi $Extraccion 'V2')) { if ((N $p[7]) -eq 'Envío Datos Complementarios' -and -not $vistos.ContainsKey((N $p[0]) + '|' + $p[7])) { $alta += [pscustomobject]@{ raw = $p; subgrupo = 'Envío datos complementarios' } } }
$lines = @('nombre,cuit,subgrupo,antiguedad_onboarding,drogueria_nodo,leads'); $origen = @{}
foreach ($a in $alta) {
  $p = $a.raw; $nom = Corto $p[0]; $pbiCuit = $p[1]; $etapa = N $p[7]; $leads = [int]$p[8]
  $pr = $null; if ($pByNS.ContainsKey("$nom|$($a.subgrupo)")) { $pr = $pByNS["$nom|$($a.subgrupo)"] } elseif ($pByN.ContainsKey($nom)) { $pr = $pByN[$nom] }
  $generico = $nom -match '\[Validar\]$' -and $nom -match '^Farmacia \[Validar\]$|^farmacia \[Validar\]$'
  $cuit = $pbiCuit; $drog = $null; $via = ''
  $co = @($corr | Where-Object { $_.nombre -eq $nom -and $_.subgrupo -eq $a.subgrupo }) | Select-Object -First 1
  if ($co) { $cuit = $co.cuit; $drog = $co.drogueria_nodo; $via = 'correccion' }
  elseif ($generico) { $drog = 'Sin dato (no está en CRM)'; $via = 'validar' }
  else {
    if ($pbiCuit) { $r = DrogCrm $crm $pbiCuit $nom $etapa; if (-not (SinDrog $r.drog)) { $drog = $r.drog; $via = 'crm-cuit' } }
    if (-not $drog -and $pr -and -not (SinDrog $pr.drogueria_nodo)) { $drog = $pr.drogueria_nodo; if (-not $cuit) { $cuit = $pr.cuit }; $via = 'semana-anterior' }
    if (-not $drog) { $r = DrogCrm $crm '' $nom $etapa; $drog = $r.drog; if (-not $cuit) { $cuit = $r.cuit }; $via = if (SinDrog $r.drog) { 'sin-dato' } else { 'crm-nombre' } }
    if (-not $cuit -and $pr -and $pr.cuit) { $cuit = $pr.cuit }
  }
  $origen[$via] = [int]$origen[$via] + 1
  $bl = $buck[(N $p[0]) + '|' + $etapa]
  if ($bl -and $leads -gt 1 -and $bl.Count -gt 1 -and (($bl.Values | Measure-Object -Sum).Sum -eq $leads)) {
    foreach ($kb in ($bl.Keys | Sort-Object)) { $lines += ((Q $nom), (Q $cuit), (Q $a.subgrupo), (Q $kb), (Q $drog), $bl[$kb]) -join ',' }
  } else {
    $ant = if ($bl) { @($bl.Keys | Sort-Object -Descending)[0] } elseif ($pr -and $pr.antiguedad_onboarding -match '^[1-5] ') { $pr.antiguedad_onboarding } else { '1 · 0-30 días' }
    $lines += ((Q $nom), (Q $cuit), (Q $a.subgrupo), (Q $ant), (Q $drog), $leads) -join ','
  }
  $est = if ($a.subgrupo -in @('Anterior a firma', 'Pendiente de firma')) { 'nuevas' } else { 'en_alta' }
  [void]$foto.Add([pscustomobject]@{ estado = $est; detalle = $a.subgrupo; nombre = (N $p[0]); cuit = $pbiCuit; leads = $leads })
}
EscribirCsv (S 'en_alta.csv') $lines
"En alta/Nuevas: $($alta.Count) filas | origen de la droguería: " + (($origen.GetEnumerator() | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ' ')
$alta | Group-Object subgrupo | ForEach-Object { "   {0}: {1} leads" -f $_.Name, (($_.Group | ForEach-Object { [int]$_.raw[8] }) | Measure-Object -Sum).Sum }

# ---------- Por activar / Sin uso / En uso ----------
$prevDrog = @{}
foreach ($f in 'por_activar.csv', 'en_uso.csv', 'sin_uso.csv') { if (Test-Path (A $f)) { Import-Csv (A $f) -Encoding UTF8 | ForEach-Object { if ($_.cuit -and -not (SinDrog $_.drogueria_nodo) -and -not $prevDrog.ContainsKey($_.cuit)) { $prevDrog[$_.cuit] = $_.drogueria_nodo } } } }
foreach ($k in @(@('PA', 'por_activar', 'por_activar.csv', 'Por activar'), @('SU', 'sin_uso', 'sin_uso.csv', 'Sin uso'), @('EU', 'en_uso', 'en_uso.csv', 'En uso'))) {
  $lines = @('nombre,cuit,fecha_legajo_aprobado,estado,antiguedad_alta,drogueria_nodo'); $n = 0
  foreach ($p in (LeerPbi $Extraccion $k[0])) {
    $nom = Corto $p[0]; $d = ParseD $p[6]; $f = if ($d) { $d.ToString('yyyy-MM-dd') } else { '' }
    $cu = $p[1]
    # Corrección fija del usuario (nombre + estado: «Por activar», «Sin uso», «En uso»): pisa CUIT y droguería
    $co = @($corr | Where-Object { $_.nombre -eq $nom -and $_.subgrupo -eq $k[3] }) | Select-Object -First 1
    if ($co -and $co.cuit) { $cu = $co.cuit }
    if ($co -and $co.drogueria_nodo) { $dr = $co.drogueria_nodo }
    else {
      $r = DrogCrm $crm $cu $nom ''; $dr = $r.drog
      if ((SinDrog $dr) -and $cu -and $prevDrog.ContainsKey($cu)) { $dr = $prevDrog[$cu] }
    }
    $lines += ((Q $nom), $cu, $f, (Q (N $p[7])), (Q (BucketAprobado $d $Corte)), (Q $dr)) -join ','; $n++
    [void]$foto.Add([pscustomobject]@{ estado = $k[1]; detalle = (N $p[7]); nombre = (N $p[0]); cuit = $cu; leads = 1 })
  }
  EscribirCsv (S $k[2]) $lines; "$($k[1]): $n"
}
$eu = Import-Csv (S 'en_uso.csv') -Encoding UTF8
$res = @('antiguedad_alta,farmacias'); foreach ($b in '0-30 días', '31-90 días', '91-180 días', '181-365 días', 'Más de 365 días') { $res += "$b,$(@($eu | Where-Object antiguedad_alta -eq $b).Count)" }
EscribirCsv (S 'en_uso_resumen.csv') $res

# ---------- Aprobadas sin IMEI: droguería ----------
$otros = @{}; foreach ($f in 'por_activar.csv', 'en_uso.csv', 'sin_uso.csv', 'en_alta.csv') { Import-Csv (S $f) -Encoding UTF8 | ForEach-Object { if ($_.cuit -and -not (SinDrog $_.drogueria_nodo) -and -not $otros.ContainsKey($_.cuit)) { $otros[$_.cuit] = $_.drogueria_nodo } } }
$si = Import-Csv (S 'sin_imei.csv') -Encoding UTF8
$lines = @('numero_cuenta,razon_social,cuit,fecha_alta,motivo,antiguedad_alta,info_operaciones,agrupacion,nueva_vs_anterior,drogueria_nodo')
foreach ($r in $si) {
  $d = (DrogCrm $crm $r.cuit $r.razon_social '').drog; if ((SinDrog $d) -and $otros.ContainsKey($r.cuit)) { $d = $otros[$r.cuit] }
  $lines += ((Q $r.numero_cuenta), (Q $r.razon_social), (Q $r.cuit), $r.fecha_alta, (Q $r.motivo), (Q $r.antiguedad_alta), (Q $r.info_operaciones), (Q $r.agrupacion), $r.nueva_vs_anterior, (Q $d)) -join ','
  [void]$foto.Add([pscustomobject]@{ estado = 'aprobadas'; detalle = "Cuenta BHUB $($r.numero_cuenta)"; nombre = $r.razon_social; cuit = $r.cuit; leads = 1 })
}
EscribirCsv (S 'sin_imei.csv') $lines; "aprobadas sin IMEI: $($si.Count)"

# ---------- Ingresos de los últimos 30 / 7 días ----------
$n7 = @{}; foreach ($p in (LeerPbi $Extraccion 'N7')) { $n7[(N $p[0]) + '|' + $p[1]] = 1 }
$prevN = @{}; if (Test-Path (A 'nuevas.csv')) { Import-Csv (A 'nuevas.csv') -Encoding UTF8 | ForEach-Object { if ($_.cuit) { $prevN[(Corto $_.nombre)] = $_.cuit } } }
$lines = @('nombre,cuit,estado_actual,fecha_legajo_aprobado,ultimos_7_dias,origen_cuit'); $n = 0; $n7c = 0
foreach ($p in (LeerPbi $Extraccion 'N30')) {
  if ((N $p[7]) -eq 'Activa') { continue }   # cuentas sin lead de onboarding
  $nom = Corto $p[0]; $cuit = $p[1]; $orig = 'Power BI'
  if (-not $cuit) {
    if ($nom -match '\[Validar\]') { $orig = 'Sin CUIT (nombre a validar)' }
    elseif ($prevN.ContainsKey($nom)) { $cuit = $prevN[$nom]; $orig = 'CRM Odoo' }
    else { $r = DrogCrm $crm '' $nom ''; if ($r.cuit) { $cuit = $r.cuit; $orig = 'CRM Odoo' } else { $orig = 'Sin CUIT (no está en CRM o nombre repetido)' } }
  }
  $d = ParseD $p[6]; $f = if ($d) { $d.ToString('yyyy-MM-dd') } else { '' }
  $s7 = if ($n7.ContainsKey((N $p[0]) + '|' + $p[1])) { 'Sí' } else { 'No' }; if ($s7 -eq 'Sí') { $n7c++ }
  $lines += ((Q $nom), (Q $cuit), (Q (N $p[7])), $f, $s7, (Q $orig)) -join ','; $n++
}
EscribirCsv (S 'nuevas.csv') $lines; "ingresos 30 días: $n (7 días: $n7c)"

# ---------- Digi V1 ----------
$v1prev = @{}; if (Test-Path (A 'digi_v1.csv')) { Import-Csv (A 'digi_v1.csv') -Encoding UTF8 | ForEach-Object { $v1prev[(N $_.nombre)] = $_ } }
$lines = @('nombre,cuit,drogueria_nodo,fecha_inicio_onboarding,provincia,ciudad,estado'); $n = 0
foreach ($p in (LeerPbi $Extraccion 'V1')) { $nom = Corto $p[0]; $o = $v1prev[$nom]; if ($o) { $lines += ((Q $o.nombre), (Q $o.cuit), (Q $o.drogueria_nodo), $o.fecha_inicio_onboarding, (Q $o.provincia), (Q $o.ciudad), (Q $o.estado)) -join ',' } else { $lines += ((Q $nom), (Q $p[1]), '', '', '', '', (Q (N $p[7]))) -join ',' }; $n++ }
EscribirCsv (S 'digi_v1.csv') $lines; "Digi V1: $n"

# ---------- Tendencia mensual ----------
$mesClave = "$MesParcial-01"; $hay = $false
$am = foreach ($l in [IO.File]::ReadAllLines((A 'altas_mes.csv'), $enc)) {
  if ($l -like 'mes,*') { $l; continue }
  $p = $l -split ','
  if ($p[0] -eq $mesClave) { $hay = $true; "$mesClave,$AltasMesParcial,No"; continue }
  if ($p[2] -eq 'No' -and $p[0] -lt $mesClave) {
    if ($AltasMesAnterior -lt 0) { Write-Warning "El mes $($p[0]) estaba parcial ($($p[1])): pasar -AltasMesAnterior con su total final." ; $l } else { "$($p[0]),$AltasMesAnterior,Sí" }
    continue
  }
  $l
}
if (-not $hay) { $am += "$mesClave,$AltasMesParcial,No" }
EscribirCsv (S 'altas_mes.csv') $am
if (-not (Test-Path (S 'tiempo_alta.csv'))) { Copy-Item (A 'tiempo_alta.csv') (S 'tiempo_alta.csv') }

# ---------- Foto semanal ----------
$fl = @('corte,estado,detalle,clave,nombre,cuit,leads')
foreach ($r in $foto) { $n = ($r.nombre.ToLowerInvariant() -replace '^oportunidad de ', '' -replace '\s+', ' ').Trim(); $cl = if ($r.cuit) { "$($r.cuit)|$n" } else { "s/cuit|$n" }; $fl += ($corteTxt, $r.estado, (Q $r.detalle), (Q $cl), (Q $r.nombre), $r.cuit, $r.leads) -join ',' }
$fd = Join-Path $Repo "informes\mapa-farmacias\fotos\foto_$corteTxt.csv"
EscribirCsv $fd $fl
"foto: $fd"; $foto | Group-Object estado | ForEach-Object { "   {0,-12} filas {1,5} leads {2,5}" -f $_.Name, $_.Count, (($_.Group | ForEach-Object { $_.leads }) | Measure-Object -Sum).Sum }
