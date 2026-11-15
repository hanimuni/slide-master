# Export a deck's slide show as mp4. video.ps1 -Deck a.pptx -Out a.mp4 [-Stay 3.5] [-Height 1080]
param([Parameter(Mandatory)][string]$Deck, [Parameter(Mandatory)][string]$Out, [double]$Stay = 3.5, [int]$Height = 1080)
$ErrorActionPreference = 'Stop'
if (Test-Path $Out) { Remove-Item $Out -Force }
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($Deck, -1, 0, 0)
try {
    $pres.CreateVideo($Out, $true, $Stay, $Height, 30, 85)
    while ($pres.CreateVideoStatus -in 1, 2) { Start-Sleep -Seconds 3 }
    if ($pres.CreateVideoStatus -ne 3) { throw "video export failed, status $($pres.CreateVideoStatus)" }
    "video -> $Out"
} finally { $pres.Close(); $app.Quit() }
