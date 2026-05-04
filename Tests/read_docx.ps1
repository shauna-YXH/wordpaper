$zipPath = 'c:\Users\yxh_s\Desktop\Grain boundary stability\Notes.docx'
$dest = Join-Path $env:TEMP 'docx_read_test'
if (Test-Path $dest) { Remove-Item $dest -Recurse -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::ExtractToDirectory($zipPath, $dest)
$docXmlPath = Join-Path $dest 'word\document.xml'
if (-Not (Test-Path $docXmlPath)) { Write-Error "Missing document.xml"; exit 1 }
[xml]$doc = Get-Content $docXmlPath -Raw
$ns = @{w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
$paras = $doc.SelectNodes('//w:p',$ns)
$count = [math]::Min(30,$paras.Count)
for ($i=0; $i -lt $count; $i++) {
    $texts = $paras[$i].SelectNodes('.//w:t',$ns) | ForEach-Object { $_.InnerText }
    if ($texts) { Write-Output ('PARA{0}: {1}' -f ($i+1), ($texts -join '')) }
}
Remove-Item $dest -Recurse -Force
