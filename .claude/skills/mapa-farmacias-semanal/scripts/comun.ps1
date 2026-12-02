# Funciones compartidas por los scripts del Mapa de Farmacias. Se carga con:  . "$PSScriptRoot\comun.ps1"
$script:enc = New-Object Text.UTF8Encoding $false
$script:stop = @('oportunidad','de','del','la','las','los','el','farmacia','farmacias','fcia','y','validar','nueva','sa','srl','scs')

function N([string]$s) { ($s -replace ' ', ' ' -replace '\s+', ' ').Trim() }
function Corto([string]$s) { (N $s) -replace '^Oportunidad de ', '' }
function Q($s) { $s = [string]$s; if ($s -match '[",]') { '"' + $s.Replace('"','""') + '"' } else { $s } }
function Toks([string]$s) {
  $s = $s.Normalize([Text.NormalizationForm]::FormD)
  $s = -join ($s.ToCharArray() | Where-Object { [Globalization.CharUnicodeInfo]::GetUnicodeCategory($_) -ne 'NonSpacingMark' })
  $s = $s.ToLowerInvariant() -replace '[^a-z0-9 ]', ' '
  ((@($s -split '\s+' | Where-Object { $_ -and ($script:stop -notcontains $_) } | Sort-Object -Unique)) -join ' ')
}
function ParseD([string]$s) {
  if ($s -match '^(\d{1,2})/(\d{1,2})/(\d{2,4})$') { $y = [int]$Matches[3]; if ($y -lt 100) { $y += 2000 }; return [datetime]::new($y, [int]$Matches[2], [int]$Matches[1]) }
  if ($s -match '^\d{4}-\d{2}-\d{2}') { return [datetime]$s.Substring(0, 10) }
  if ($s -match '^\d+(\.\d+)?$' -and [double]$s -gt 30000) { return [datetime]::FromOADate([double]$s) }
  $null
}
function SinDrog([string]$d) { -not $d -or $d -match '^(Sin |No está|Varias)' }
function EscribirCsv([string]$ruta, $lineas) { [IO.File]::WriteAllText($ruta, (($lineas -join "`n") + "`n"), $script:enc) }

# Export del CRM Odoo (Leadoportunidad) pasado a texto con exportar_crm.ps1
# columnas: 0 CUIT formateado | 1 Cliente | 2 Etapa | 3 Droguería Nodo | 4 inicio | 5 legajo aprobado | 6 ya operó | 7 estado | 8 ciudad | 9 observado
function CargarCrm([string]$ruta) {
  $crm = foreach ($l in [IO.File]::ReadAllLines($ruta, $script:enc)) {
    if (-not $l) { continue }
    $p = $l -split "`t"
    [pscustomobject]@{ cuit = ($p[0] -replace '\D', ''); nombre = $p[1]; key = (Toks $p[1]); etapa = $p[2]; drog = ($p[3] -replace '^Droguería ', '').Trim(); inicio = (ParseD $p[4]); aprobado = $p[5]; observado = $p[9] }
  }
  $porCuit = @{}; $porNombre = @{}
  foreach ($c in $crm) {
    if ($c.cuit) { if (-not $porCuit.ContainsKey($c.cuit)) { $porCuit[$c.cuit] = New-Object System.Collections.ArrayList }; [void]$porCuit[$c.cuit].Add($c) }
    if ($c.key) { if (-not $porNombre.ContainsKey($c.key)) { $porNombre[$c.key] = New-Object System.Collections.ArrayList }; [void]$porNombre[$c.key].Add($c) }
  }
  [pscustomobject]@{ filas = $crm; porCuit = $porCuit; porNombre = $porNombre }
}

# Droguería (y CUIT si se puede) de una farmacia según el CRM.
# etapa: si se da, entre varios candidatos se prefieren los de esa etapa del CRM.
function DrogCrm($crm, [string]$cuit, [string]$nombre, [string]$etapa) {
  $c = @(); $via = ''
  if ($cuit -and $crm.porCuit.ContainsKey($cuit)) { $c = @($crm.porCuit[$cuit]); $via = 'cuit' }
  else { $k = Toks $nombre; if ($k -and $crm.porNombre.ContainsKey($k)) { $c = @($crm.porNombre[$k]); $via = 'nombre' } }
  if (-not $c.Count) { return [pscustomobject]@{ drog = 'Sin dato (no está en CRM)'; cuit = ''; via = '' } }
  if ($etapa) { $e = @($c | Where-Object { $_.etapa -eq $etapa }); if ($e.Count) { $c = $e } }
  $d = @($c | Where-Object { $_.drog } | ForEach-Object { $_.drog } | Sort-Object -Unique)
  $cu = @($c | ForEach-Object { $_.cuit } | Where-Object { $_ } | Sort-Object -Unique)
  $cuitOut = if ($cu.Count -eq 1) { $cu[0] } else { '' }
  if ($d.Count -eq 1) { return [pscustomobject]@{ drog = $d[0]; cuit = $cuitOut; via = $via } }
  if ($d.Count -gt 1 -and $via -eq 'cuit') {
    $k = Toks $nombre; $m = @($c | Where-Object { $_.key -eq $k -and $_.drog } | ForEach-Object { $_.drog } | Sort-Object -Unique)
    if ($m.Count -eq 1) { return [pscustomobject]@{ drog = $m[0]; cuit = $cuitOut; via = $via } }
    return [pscustomobject]@{ drog = 'Varias (mismo CUIT)'; cuit = $cuitOut; via = $via }
  }
  if ($d.Count -gt 1) { return [pscustomobject]@{ drog = 'Sin dato (nombre repetido en varias droguerías)'; cuit = $cuitOut; via = $via } }
  return [pscustomobject]@{ drog = 'Sin droguería en CRM'; cuit = $cuitOut; via = $via }
}

# Lee un listado bajado de Power BI (Export funnel), sin la línea ##TAG / ##END.
# columnas: 0 Nombre | 1 CUIT | 2 nubceo | 3-5 trx | 6 legajo aprobado | 7 estado | 8 leads
function LeerPbi([string]$carpeta, [string]$tag) {
  $f = Join-Path $carpeta "$tag.txt"
  if (-not (Test-Path $f)) { throw "Falta el listado de Power BI $tag.txt en $carpeta" }
  [IO.File]::ReadAllLines($f, $script:enc) | Where-Object { $_ -and $_ -notlike '##*' } | ForEach-Object { , ($_ -split "`t") }
}

# Rango de antigüedad del legajo aprobado (Por activar, En uso, Sin uso)
function BucketAprobado($d, [datetime]$ref) {
  if (-not $d) { return 'Sin fecha' }
  $n = ($ref - $d).Days
  if ($n -le 30) { '0-30 días' } elseif ($n -le 90) { '31-90 días' } elseif ($n -le 180) { '91-180 días' } elseif ($n -le 365) { '181-365 días' } else { 'Más de 365 días' }
}
