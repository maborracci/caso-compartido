<#
  Compara la foto de la semana anterior con la nueva y arma el cuadro de stock del reporte:
  stock inicial (foto anterior), entradas, salidas y stock final por estado.
  - Las farmacias se siguen por nombre normalizado (en Nuevas casi ningún lead trae CUIT); Aprobadas por número de cuenta BHUB.
  - Nuevas y En alta cuentan leads (columna leads de la foto); Por activar, En uso y Sin uso cuentan cuentas.
  Escribe: <Salida>\stock_inicial.csv (dataset del reporte), informes\mapa-farmacias\stock_base_<corte>.csv
           e informes\mapa-farmacias\movimientos\<ant>_a_<corte>_movimientos.csv
  Uso: .\armar_stock.ps1 -Repo <repo> -FotoAnterior <...\foto_2026-11-24.csv> -FotoActual <...\foto_2026-12-01.csv> -Salida <datos\2026-12-01>
#>
param([Parameter(Mandatory)][string]$Repo, [Parameter(Mandatory)][string]$FotoAnterior, [Parameter(Mandatory)][string]$FotoActual, [Parameter(Mandatory)][string]$Salida)
. "$PSScriptRoot\comun.ps1"
$orden = @('nuevas', 'en_alta', 'aprobadas', 'por_activar', 'en_uso', 'sin_uso')
$porLeads = @('nuevas', 'en_alta')
function Clave($f) { if ($f.estado -eq 'aprobadas') { $f.detalle } else { Toks $f.nombre } }
function Cuenta($filas) {
  $h = @{}; foreach ($e in $orden) { $h[$e] = @{} }
  foreach ($f in $filas) { if ($h.ContainsKey($f.estado)) { $k = Clave $f; $w = if ($porLeads -contains $f.estado -and $f.PSObject.Properties['leads'] -and $f.leads) { [int]$f.leads } else { 1 }; $h[$f.estado][$k] = $w + [int]$h[$f.estado][$k] } }
  $h
}
$a = Import-Csv $FotoAnterior -Encoding UTF8; $b = Import-Csv $FotoActual -Encoding UTF8
$corteA = $a[0].corte; $corteB = $b[0].corte
$ca = Cuenta $a; $cb = Cuenta $b
$movs = New-Object System.Collections.ArrayList; $res = @{}
foreach ($e in $orden) {
  $ent = 0; $sal = 0
  foreach ($k in (@($ca[$e].Keys) + @($cb[$e].Keys) | Sort-Object -Unique)) {
    $d = [int]$cb[$e][$k] - [int]$ca[$e][$k]
    if ($d -eq 0) { continue }
    $otro = if ($d -gt 0) { $orden | Where-Object { $_ -ne $e -and $_ -ne 'aprobadas' -and $ca[$_].ContainsKey($k) -and -not $cb[$_].ContainsKey($k) } | Select-Object -First 1 } else { $orden | Where-Object { $_ -ne $e -and $_ -ne 'aprobadas' -and $cb[$_].ContainsKey($k) -and -not $ca[$_].ContainsKey($k) } | Select-Object -First 1 }
    if ($d -gt 0) { $ent += $d } else { $sal += -$d }
    if ($e -ne 'aprobadas') { [void]$movs.Add([pscustomobject]@{ estado = $e; tipo = $(if ($d -gt 0) { 'entrada' } else { 'salida' }); desde_hacia = $(if ($otro) { $otro } else { 'fuera_del_reporte' }); clave = $k; n = [math]::Abs($d) }) }
  }
  $ini = [int](($ca[$e].Values | Measure-Object -Sum).Sum); $fin = [int](($cb[$e].Values | Measure-Object -Sum).Sum)
  if ($ini + $ent - $sal -ne $fin) { Write-Warning "$e no cierra: $ini + $ent - $sal <> $fin" }
  $res[$e] = [pscustomobject]@{ ini = $ini; ent = $ent; sal = $sal; fin = $fin }
}
$def = [ordered]@{
  nuevas      = @('Nuevas', 'Alta en proceso (1/2) + Alta en proceso (2/2) no observadas', 'Comercial')
  en_alta     = @('En alta', 'Alta en proceso (2/2) observadas + Envío datos complementarios', 'Compliance')
  aprobadas   = @('Aprobadas y pendientes de configuración', 'Cuenta PV activa en BHUB sin IMEI asociado (excluye cuentas fuera de análisis y Antigua Farmacia Pinal)', 'Operaciones')
  por_activar = @('Por activar', 'Sin transacciones en su historial', 'Growth')
  en_uso      = @('En uso', 'Realizó al menos 1 transacción en los últimos 30 días', 'Growth')
  sin_uso     = @('Sin uso', 'Operó alguna vez y no tuvo transacciones en los últimos 30 días', 'Growth')
}
$l1 = @('orden,estado_id,estado,definicion,stock_inicial,entradas,salidas,owner'); $l2 = @('orden,estado_id,estado,definicion,stock_inicial,owner'); $i = 0
foreach ($e in $def.Keys) { $i++; $d = $def[$e]; $r = $res[$e]
  $l1 += ($i, $e, (Q $d[0]), (Q $d[1]), $r.ini, $r.ent, $r.sal, $d[2]) -join ','
  $l2 += ($i, $e, (Q $d[0]), (Q $d[1]), $r.fin, $d[2]) -join ',' }
EscribirCsv (Join-Path $Salida 'stock_inicial.csv') $l1
EscribirCsv (Join-Path $Repo "informes\mapa-farmacias\stock_base_$corteB.csv") $l2
$md = Join-Path $Repo 'informes\mapa-farmacias\movimientos'; New-Item -ItemType Directory -Force $md | Out-Null
$movs | Export-Csv (Join-Path $md "${corteA}_a_${corteB}_movimientos.csv") -NoTypeInformation -Encoding UTF8
"Stock $corteA -> $corteB"
foreach ($e in $orden) { $r = $res[$e]; "{0,-12} {1,6} +{2,-4} -{3,-4} = {4,6}" -f $e, $r.ini, $r.ent, $r.sal, $r.fin }
"Movimientos:"; $movs | Group-Object estado, tipo, desde_hacia | Sort-Object Name | ForEach-Object { "{0,5}  {1}" -f (($_.Group | Measure-Object n -Sum).Sum), $_.Name }
