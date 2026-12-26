$ErrorActionPreference = "Stop"
$out = "D:\blil\_render"
if (!(Test-Path $out)) { New-Item -ItemType Directory -Path $out | Out-Null }
$ppt = New-Object -ComObject PowerPoint.Application
$pres = $ppt.Presentations.Open("D:\blil\Budget.pptx", $true, $false, $false)
$s = $pres.Slides[10]
$s.Export("$out\top10.png", "PNG", 1600, 900)
$pres.Close()
$ppt.Quit()
Write-Output "exported"
