# Decodifica el resultado de una exportación a PDF de Claude Docs (JSON con data.bytes_b64,
# guardado en un archivo cuando el resultado es grande) y escribe el PDF.
param([string]$JsonPath, [string]$OutFile)

$j = [IO.File]::ReadAllText($JsonPath) | ConvertFrom-Json
# A veces el resultado viene envuelto en una lista de bloques [{type, text}] con el JSON dentro de text.
if ($j -is [array]) { $j = ($j | Where-Object { $_.text -match 'bytes_b64' } | Select-Object -First 1).text | ConvertFrom-Json }
[IO.File]::WriteAllBytes($OutFile, [Convert]::FromBase64String($j.data.bytes_b64))
$s = [Text.Encoding]::ASCII.GetString([IO.File]::ReadAllBytes($OutFile))
"{0}: {1} bytes, {2} páginas, {3} imágenes" -f (Split-Path $OutFile -Leaf), (Get-Item $OutFile).Length, $j.data.pages, ([regex]::Matches($s, '/Subtype\s*/Image')).Count
