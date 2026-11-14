# Force a built recipe onto the creative-yellow-blob palette.
# Catalog recipes carry their own hard-coded colours (several are designed for a near-black page), so a built
# scene is off-system until every fill and every glyph has been mapped. Rules, applied depth-first through groups:
#   slide background        -> #FFFFFF
#   fill darker than L .35  -> #F2F2F2   (a dark card becomes a light card)
#   fill in the yellow band -> kept      (that is already the accent)
#   text lighter than L .82 -> #404040   (white-on-dark becomes ink-on-light)
#   text in the yellow band -> #404040   (#F9DB2F on white is 1.38:1 - unreadable)
#   line darker than L .35  -> #D9D9D9
# Reports what it changed so the pass can be checked rather than trusted.
param(
    [Parameter(Mandatory)][string]$Deck,
    [Parameter(Mandatory)][string]$Out,
    [string]$Ink = '#404040',
    [string]$Card = '#F2F2F2',
    [string]$Rule = '#D9D9D9'
)
$ErrorActionPreference = 'Stop'

function ToBgr([string]$hex) { $h = $hex.TrimStart('#'); [int]('0x' + $h.Substring(4, 2) + $h.Substring(2, 2) + $h.Substring(0, 2)) }
function FromBgr([int]$bgr) { '{0:X2}{1:X2}{2:X2}' -f ($bgr -band 0xFF), (($bgr -shr 8) -band 0xFF), (($bgr -shr 16) -band 0xFF) }
function Lum([int]$bgr) {
    $r = ($bgr -band 0xFF) / 255.0; $g = (($bgr -shr 8) -band 0xFF) / 255.0; $b = (($bgr -shr 16) -band 0xFF) / 255.0
    0.2126 * $r + 0.7152 * $g + 0.0722 * $b
}
function IsYellow([int]$bgr) {
    $r = $bgr -band 0xFF; $g = ($bgr -shr 8) -band 0xFF; $b = ($bgr -shr 16) -band 0xFF
    ($r -gt 180) -and ($g -gt 150) -and ($b -lt 140) -and (($r - $b) -gt 70)
}

$INK = ToBgr $Ink; $CARD = ToBgr $Card; $RULE = ToBgr $Rule
$script:n = @{ bg = 0; fill = 0; text = 0; line = 0 }

function Walk($shapes) {
    foreach ($sh in $shapes) {
        if ($sh.Type -eq 6) { Walk $sh.GroupItems; continue }          # group: recurse, do not paint the wrapper
        try {
            if ($sh.Fill.Visible -eq -1 -and $sh.Fill.Type -eq 1) {     # 1 = solid
                $c = $sh.Fill.ForeColor.RGB
                if (-not (IsYellow $c) -and (Lum $c) -lt 0.35) { $sh.Fill.ForeColor.RGB = $CARD; $script:n.fill++ }
            }
        } catch {}
        try {
            if ($sh.Line.Visible -eq -1) {
                $c = $sh.Line.ForeColor.RGB
                if (-not (IsYellow $c) -and (Lum $c) -lt 0.35) { $sh.Line.ForeColor.RGB = $RULE; $script:n.line++ }
            }
        } catch {}
        try {
            if ($sh.HasTextFrame -eq -1 -and $sh.TextFrame.HasText -eq -1) {
                $rng = $sh.TextFrame.TextRange
                for ($i = 1; $i -le $rng.Runs().Count; $i++) {
                    $run = $rng.Runs($i); $c = $run.Font.Color.RGB
                    if ((Lum $c) -gt 0.82 -or (IsYellow $c)) { $run.Font.Color.RGB = $INK; $script:n.text++ }
                }
            }
        } catch {}
    }
}

$app = New-Object -ComObject PowerPoint.Application
$pres = $null
try {
    $pres = $app.Presentations.Open((Resolve-Path $Deck).Path, -1, -1, 0)
    foreach ($sl in $pres.Slides) {
        # Repaint any SOLID background that is not already white: the system fixes the canvas to #FFFFFF, and a
        # recipe's own tint or dark canvas would be the one screen out of step. A picture background (GridCells
        # puts the cover photo there) must survive - forcing Solid() on it deletes the photo.
        $bg = $sl.Background.Fill
        if ($bg.Type -eq 1 -and $bg.ForeColor.RGB -ne 0xFFFFFF) {
            $sl.FollowMasterBackground = 0
            $bg.Solid(); $bg.ForeColor.RGB = 0xFFFFFF; $script:n.bg++
        }
        Walk $sl.Shapes
    }
    $pres.SaveAs($Out, 24)
    Write-Host ("palette pass: {0} slide bg, {1} fills, {2} lines, {3} text runs -> {4}" -f $n.bg, $n.fill, $n.line, $n.text, $Out)
}
finally {
    if ($pres) { try { $pres.Close() } catch {} }
    try { $app.Quit() } catch {}
}
