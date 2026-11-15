# Export every slide of a deck as PNG. shots.ps1 -Deck a.pptx -OutDir dir [-Width 960]
param([Parameter(Mandatory)][string]$Deck, [Parameter(Mandatory)][string]$OutDir, [int]$Width = 960)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
Get-ChildItem $OutDir -Filter '*.png' | Remove-Item -Force
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($Deck, -1, 0, 0)
try {
    foreach ($i in 1..$pres.Slides.Count) {
        $f = Join-Path $OutDir ('{0:00}.png' -f $i)
        $pres.Slides($i).Export($f, 'PNG', $Width, [int]($Width * 9 / 16))
    }
    "exported $($pres.Slides.Count) slides to $OutDir"
} finally { $pres.Close(); $app.Quit() }
