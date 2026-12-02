<#
  Rangos de Fecha de Alta para bajar de Power BI (Export funnel) los listados de antigüedad de En proceso V2,
  y los de ingresos de los últimos 30 y 7 días, según la fecha de corte del reporte.
  Uso: .\rangos_fechas.ps1 -Corte 2026-12-01 -UltimoDato 2026-11-27
  -UltimoDato: último día con datos de Fecha de Alta en Power BI (el máximo que acepta el slicer).
#>
param([Parameter(Mandatory)][datetime]$Corte, [Parameter(Mandatory)][datetime]$UltimoDato)
function F($d) { $d.ToString('dd/MM/yyyy') }
$r = $Corte
@(
  [pscustomobject]@{ listado = 'B0_30';   desde = F $r.AddDays(-30);  hasta = F $UltimoDato }
  [pscustomobject]@{ listado = 'B31_60';  desde = F $r.AddDays(-60);  hasta = F $r.AddDays(-31) }
  [pscustomobject]@{ listado = 'B61_90';  desde = F $r.AddDays(-90);  hasta = F $r.AddDays(-61) }
  [pscustomobject]@{ listado = 'B91_180'; desde = F $r.AddDays(-180); hasta = F $r.AddDays(-91) }
  [pscustomobject]@{ listado = 'B180';    desde = '15/10/2024';      hasta = F $r.AddDays(-181) }
  [pscustomobject]@{ listado = 'N30';     desde = F $r.AddDays(-30);  hasta = F $UltimoDato }
  [pscustomobject]@{ listado = 'N7';      desde = F $r.AddDays(-7);   hasta = F $UltimoDato }
) | Format-Table -AutoSize
"Para B180 poner primero la fecha de inicio y después la de fin (si fin < inicio, Power BI la ignora)."
