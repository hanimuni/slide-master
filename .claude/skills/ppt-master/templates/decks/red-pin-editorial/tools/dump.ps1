# Print every shape of the given slides: index, name, type, position, fill, line, text and font size.
param([Parameter(Mandatory)][string]$Deck, [Parameter(Mandatory)][int[]]$Slides)
$ErrorActionPreference = 'Stop'
function Hex($bgr) { '{0:X2}{1:X2}{2:X2}' -f ($bgr -band 0xFF), (($bgr -shr 8) -band 0xFF), (($bgr -shr 16) -band 0xFF) }
function Walk($shapes, $path) {
    foreach ($s in $shapes) {
        $tag = "$path$($s.Name)"
        $fill = ''; $line = ''; $txt = ''; $size = ''
        try { if ($s.Fill.Visible) { $fill = Hex $s.Fill.ForeColor.RGB } } catch {}
        try { if ($s.Line.Visible) { $line = Hex $s.Line.ForeColor.RGB } } catch {}
        try { if ($s.HasTextFrame -and $s.TextFrame.HasText) { $txt = ($s.TextFrame.TextRange.Text -replace "[\r\n]+", ' / '); $size = $s.TextFrame.TextRange.Font.Size } } catch {}
        '{0,-22} t{1,-3} x{2,6:N0} y{3,6:N0} w{4,6:N0} h{5,6:N0} f#{6,-7} l#{7,-7} {8,5} {9}' -f $tag, $s.Type, $s.Left, $s.Top, $s.Width, $s.Height, $fill, $line, $size, $txt
        if ($s.Type -eq 6) { Walk $s.GroupItems "$tag > " }
    }
}
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($Deck, -1, 0, 0)
try {
    foreach ($i in $Slides) {
        "=== slide $i  bg #$(Hex $pres.Slides($i).Background.Fill.ForeColor.RGB) ==="
        Walk $pres.Slides($i).Shapes ''
    }
} finally { $pres.Close(); $app.Quit() }
