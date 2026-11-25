# Funciones compartidas para leer la exportación de "Detalle Pareto" del reporte "Farmapay" de Power BI.
# La exportación trae una fila por cuenta con las columnas provincia, Grupo Pareto, numero cuenta,
# Cuenta, cuit, Cant. farmacias, Q Total, $ Total y Ticket promedio. Se leen por nombre de encabezado.

$GruposPareto = @(
  @{ key = 'G1';     etiqueta = 'Grupo 1 (0%-20%)';   nombre = 'G1 (0-20%)';   accion = 'Cuenta clave: responsable asignado, seguimiento semanal y alerta si cae la actividad' },
  @{ key = 'G2';     etiqueta = 'Grupo 2 (20%-40%)';  nombre = 'G2 (20-40%)';  accion = 'Cuenta clave: responsable asignado, seguimiento semanal y alerta si cae la actividad' },
  @{ key = 'G3';     etiqueta = 'Grupo 3 (40%-60%)';  nombre = 'G3 (40-60%)';  accion = 'Desarrollo: revisión mensual y beneficios por volumen para pasar a G2' },
  @{ key = 'G4';     etiqueta = 'Grupo 4 (60%-80%)';  nombre = 'G4 (60-80%)';  accion = 'Desarrollo: campañas para aumentar la frecuencia de uso' },
  @{ key = 'G5';     etiqueta = 'Grupo 5 (80%-100%)'; nombre = 'G5 (80-100%)'; accion = 'Activación: campañas de frecuencia y capacitación en medios de cobro' },
  @{ key = 'SinTrx'; etiqueta = 'Sin trx';            nombre = 'Sin trx';      accion = 'Reactivación: contactar y relevar el motivo de baja (priorizar por transacciones históricas)' }
)
$AccionSinUso = 'Sin transacciones: validar si sigue operativa y retomar onboarding'

# Lee la exportación de "Transacciones - Detalle" (matriz Cuenta > cuit, columnas por medio de pago y Total)
# y devuelve un hashtable cuit -> importe bruto y transacciones del Total. Solo toma las filas de nivel cuit.
function Read-ImporteBruto([string]$Archivo) {
  $x = New-Object -ComObject Excel.Application
  $x.DisplayAlerts = $false
  try {
    $wb = $x.Workbooks.Open((Resolve-Path $Archivo).Path, 0, $true)
    $a = $wb.Worksheets.Item(1).UsedRange.Value2
    $wb.Close($false)
  }
  finally {
    $x.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
  }
  # Fila 1: medio de pago; fila 2: métrica. Se usan las dos columnas del grupo "Total".
  $colI = $null; $colQ = $null
  for ($c = 1; $c -le $a.GetLength(1); $c++) {
    if ([string]$a.GetValue(1, $c) -eq 'Total') {
      if ([string]$a.GetValue(2, $c) -eq '$ Total') { $colI = $c }
      if ([string]$a.GetValue(2, $c) -eq 'Q Total') { $colQ = $c }
    }
  }
  if (-not $colI -or -not $colQ) { throw "La exportación de importe bruto no tiene las columnas Total / `$ Total y Total / Q Total." }
  $res = @{}
  for ($r = 3; $r -le $a.GetLength(0); $r++) {
    $cuit = [string]$a.GetValue($r, 2)
    if ($cuit -notmatch '^\d+$') { continue }   # salta los subtotales por cuenta ("Total") y el pie
    $i = $a.GetValue($r, $colI); $q = $a.GetValue($r, $colQ)
    $res[$cuit] = [pscustomobject]@{ Importe = $(if ($i -is [double]) { $i } else { 0 }); Trx = $(if ($q -is [double]) { $q } else { 0 }) }
  }
  $res
}

# Lee la hoja "Todas" de un Excel de farmacias por grupo ya generado (Farmacias_por_grupo_Pareto_al_*.xlsx)
# y devuelve un hashtable N° cuenta -> {Grupo, Cuit, Nombre, Trx}. Sirve para comparar con el corte anterior
# sin depender de la exportación cruda, que no se guarda.
function Read-ListadoPareto([string]$Archivo) {
  $x = New-Object -ComObject Excel.Application
  $x.DisplayAlerts = $false
  try {
    $wb = $x.Workbooks.Open((Resolve-Path $Archivo).Path, 0, $true)
    $a = $wb.Worksheets.Item('Todas').UsedRange.Value2
    $wb.Close($false)
  }
  finally {
    $x.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
  }
  $porNombre = @{}
  foreach ($g in $GruposPareto) { $porNombre[$g.nombre] = $g.key }
  $res = @{}
  for ($r = 1; $r -le $a.GetLength(0); $r++) {
    $cuenta = [string]$a.GetValue($r, 2)
    if ($cuenta -notmatch '^\d+$' -or -not $porNombre.ContainsKey([string]$a.GetValue($r, 1))) { continue }
    $q = $a.GetValue($r, 7)
    $res[$cuenta] = [pscustomobject]@{ Grupo = $porNombre[[string]$a.GetValue($r, 1)]; Cuit = [string]$a.GetValue($r, 3); Nombre = [string]$a.GetValue($r, 4); Provincia = [string]$a.GetValue($r, 5); Trx =$(if ($q -is [double]) { $q } else { 0 }) }
  }
  $res
}

# Lee la fila "Total" de la exportación de "Detalle Pareto" (la que calcula Power BI) para controlar la suma,
# y el texto "Filtros aplicados" que Power BI agrega al pie, para controlar el criterio del corte.
function Read-TotalDetalle([string]$Archivo) {
  $x = New-Object -ComObject Excel.Application
  $x.DisplayAlerts = $false
  try {
    $wb = $x.Workbooks.Open((Resolve-Path $Archivo).Path, 0, $true)
    $a = $wb.Worksheets.Item(1).UsedRange.Value2
    $wb.Close($false)
  }
  finally {
    $x.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
  }
  $col = @{}
  for ($c = 1; $c -le $a.GetLength(1); $c++) { $col[[string]$a.GetValue(1, $c)] = $c }
  $res = [pscustomobject]@{ Trx = $null; Farmacias = $null; Filtros = '' }
  for ($r = 2; $r -le $a.GetLength(0); $r++) {
    $v = [string]$a.GetValue($r, 1)
    if ($v -eq 'Total') { $res.Trx = $a.GetValue($r, $col['Q Total']); $res.Farmacias = $a.GetValue($r, $col['Cant. farmacias']) }
    if ($v -like 'Filtros aplicados*') { $res.Filtros = $v }
  }
  $res
}

# Devuelve una fila por cuenta. EsDrogueria marca las cuentas que no son farmacias: se excluyen de los indicadores.
function Read-DetallePareto([string]$Archivo) {
  $x = New-Object -ComObject Excel.Application
  $x.DisplayAlerts = $false
  try {
    $wb = $x.Workbooks.Open((Resolve-Path $Archivo).Path, 0, $true)
    $a = $wb.Worksheets.Item(1).UsedRange.Value2
    $wb.Close($false)
  }
  finally {
    $x.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
  }

  $col = @{}
  for ($c = 1; $c -le $a.GetLength(1); $c++) { $col[[string]$a.GetValue(1, $c)] = $c }
  foreach ($h in 'provincia', 'Grupo Pareto', 'numero cuenta', 'Cuenta', 'cuit', 'Q Total', '$ Total') {
    if (-not $col.ContainsKey($h)) { throw "La exportación no tiene la columna '$h'. Revisá 'atributos tabla' y 'metricas tabla'." }
  }
  $porEtiqueta = @{}
  foreach ($g in $GruposPareto) { $porEtiqueta[$g.etiqueta] = $g }

  for ($r = 2; $r -le $a.GetLength(0); $r++) {
    $cuenta = [string]$a.GetValue($r, $col['numero cuenta'])
    if ($cuenta -notmatch '^\d+$') { continue }   # salta el Total, filas vacías y "Filtros aplicados"
    $etiqueta = [string]$a.GetValue($r, $col['Grupo Pareto'])
    if (-not $porEtiqueta.ContainsKey($etiqueta)) { throw "Grupo Pareto desconocido: '$etiqueta'" }
    $q = $a.GetValue($r, $col['Q Total']); $i = $a.GetValue($r, $col['$ Total'])
    $nombre = [string]$a.GetValue($r, $col['Cuenta'])
    [pscustomobject]@{
      Grupo = $porEtiqueta[$etiqueta].key; Cuenta = $cuenta; Cuit = [string]$a.GetValue($r, $col['cuit']); Nombre = $nombre
      Provincia = [string]$a.GetValue($r, $col['provincia'])
      Trx = $(if ($q -is [double]) { $q } else { 0 }); ImporteNeto = $(if ($i -is [double]) { $i } else { 0 })
      EsDrogueria = $nombre -match '(?i)drogu'
    }
  }
}
