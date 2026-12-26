$ErrorActionPreference = "Stop"
$out = "D:\blil\_render"
if (Test-Path $out) { Remove-Item $out -Recurse -Force }
New-Item -ItemType Directory -Path $out | Out-Null

$ppt = New-Object -ComObject PowerPoint.Application
$pres = $ppt.Presentations.Open("D:\blil\Budget.pptx", $true, $false, $false)
$i = 1
foreach ($s in $pres.Slides) {
    $path = Join-Path $out ("slide{0:d2}.png" -f $i)
    $s.Export($path, "PNG", 1600, 900)
    $i++
}
$pres.Close()
$ppt.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
Get-ChildItem $out | Select-Object Name, Length
