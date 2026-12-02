<#
  Pasa el export del CRM Odoo "CRM Odoo Leadoportunidad (crm.lead).xlsx" a texto (una fila por lead, separado por tabs).
  Uso:  .\exportar_crm.ps1 -Excel "C:\Users\...\Downloads\CRM Odoo Leadoportunidad (crm.lead).xlsx" -Salida <carpeta>\crm_lead.txt
#>
param([Parameter(Mandatory)][string]$Excel, [Parameter(Mandatory)][string]$Salida)
$enc = New-Object Text.UTF8Encoding $false
$xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($Excel, 0, $true); $ws = $wb.Worksheets.Item(1)
  $n = $ws.UsedRange.Rows.Count; $c = $ws.UsedRange.Columns.Count
  $hdr = (1..$c | ForEach-Object { $ws.Cells.Item(1, $_).Text })
  $v = $ws.Range($ws.Cells.Item(2, 1), $ws.Cells.Item($n, $c)).Value2
  $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
$esperado = 'Cliente/CUIT Formateado','Cliente','Etapa','Droguería Nodo'
for ($i = 0; $i -lt 4; $i++) { if ($hdr[$i] -ne $esperado[$i]) { Write-Warning "La columna $($i+1) del CRM es '$($hdr[$i])' (se esperaba '$($esperado[$i])'): revisar el export antes de seguir." } }
$sb = New-Object Text.StringBuilder
for ($i = 1; $i -le $n - 1; $i++) { $row = for ($j = 1; $j -le $c; $j++) { ([string]$v[$i, $j]) -replace "[`t`r`n]", ' ' }; [void]$sb.AppendLine(($row -join "`t")) }
[IO.File]::WriteAllText($Salida, $sb.ToString(), $enc)
"CRM: $($n-1) leads, $c columnas -> $Salida"
