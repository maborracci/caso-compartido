# Envía el informe por Outlook de escritorio. El destinatario es fijo: solo aborracci@farmapay.com.ar.
param([string]$Subject, [string]$HtmlBodyPath, [string[]]$Attachments = @())

# Con powershell -File la lista de adjuntos llega como un solo texto separado por comas.
$Attachments = @($Attachments | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$to = 'aborracci@farmapay.com.ar'
$o = New-Object -ComObject Outlook.Application
$m = $o.CreateItem(0)
$m.To = $to
$m.Subject = $Subject
$m.HTMLBody = Get-Content $HtmlBodyPath -Raw -Encoding UTF8
foreach ($f in $Attachments) {
  if (-not (Test-Path $f)) { throw "No existe el adjunto: $f" }
  [void]$m.Attachments.Add($f)
}
$m.Send()

# Confirma que salió de la bandeja de salida y quedó en Enviados.
$ns = $o.GetNamespace('MAPI')
for ($i = 0; $i -lt 12; $i++) {
  Start-Sleep 5
  if ($ns.GetDefaultFolder(4).Items.Count -eq 0) { break }
}
$safe = $Subject.Replace("'", "''")
$sent = $ns.GetDefaultFolder(5).Items.Restrict("[Subject] = '$safe'")
"Bandeja de salida: $($ns.GetDefaultFolder(4).Items.Count) | En Enviados: $($sent.Count) | Adjuntos: $($Attachments.Count) | Para: $to"
