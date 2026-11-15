# Conform the merged deck to the Pinterest design rules: no shadows, one red, ink/stone greys,
# exact figures, readable type. ASCII only; every Korean string arrives as a parameter.
param(
    [Parameter(Mandatory)][string]$Deck,
    [Parameter(Mandatory)][string]$Out,
    [string]$Pair1 = '',          # label under the first arrow pair (slide 12)
    [string]$Pair2 = '',          # label under the second arrow pair
    [string]$V1 = '', [string]$V2 = '', [string]$V3 = '', [string]$V4 = ''
)
$ErrorActionPreference = 'Stop'
$RED = 'E60023'; $INK = '262622'; $STONE = 'C8C8C1'; $HAIR = 'DADAD3'; $MUTE = '62625B'; $CARD = 'F6F6F3'
function Bgr([string]$hex) { $h = $hex.TrimStart('#'); [Convert]::ToInt32($h.Substring(0, 2), 16) + [Convert]::ToInt32($h.Substring(2, 2), 16) * 256 + [Convert]::ToInt32($h.Substring(4, 2), 16) * 65536 }
function Sat($bgr) { $r = $bgr -band 0xFF; $g = ($bgr -shr 8) -band 0xFF; $b = ($bgr -shr 16) -band 0xFF; (($r, $g, $b | Measure-Object -Maximum).Maximum - ($r, $g, $b | Measure-Object -Minimum).Minimum) }
function Walk($shapes, [scriptblock]$act) {
    foreach ($s in $shapes) { & $act $s; if ($s.Type -eq 6) { Walk $s.GroupItems $act } }
}
function Find($sl, [string]$name) { foreach ($s in $sl.Shapes) { if ($s.Name -eq $name) { return $s } }; $null }
function Fill($s, [string]$hex) { try { $s.Fill.Solid(); $s.Fill.ForeColor.RGB = (Bgr $hex) } catch {} }
function Stroke($s, [string]$hex) { try { $s.Line.ForeColor.RGB = (Bgr $hex) } catch {} }
function Ink($s, [string]$hex) { try { $s.TextFrame.TextRange.Font.Color.RGB = (Bgr $hex) } catch {} }
function Size($s, $pt) { try { $s.TextFrame.TextRange.Font.Size = [single]$pt } catch {} }
function Says($s, [string]$text) { try { $s.TextFrame.TextRange.Text = $text } catch {} }

$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($Deck, -1, 0, 0)
try {
    # 1. no shadows anywhere (the design allows one, on the detail card, which is added later)
    foreach ($sl in $pres.Slides) { Walk $sl.Shapes { param($s) try { $s.Shadow.Visible = 0 } catch {} } }

    # 2. slide 6 - day flow: quiet the pink decoration, exact red on the lit card
    $sl = $pres.Slides(6)
    Walk $sl.Shapes {
        param($s)
        if ($s.Name -like 'MF_*') { return }
        try { if (-not $s.Fill.Visible) { return } } catch { return }
        $h = '{0:X2}{1:X2}{2:X2}' -f ($s.Fill.ForeColor.RGB -band 0xFF), (($s.Fill.ForeColor.RGB -shr 8) -band 0xFF), (($s.Fill.ForeColor.RGB -shr 16) -band 0xFF)
        if ($h -eq 'FAD1D7') { Fill $s $CARD }                       # big blob
        elseif ($h -eq 'FCDBE0') { Fill $s 'FFFFFF' }                # chips and empty circles on the white cards
        elseif ($h -eq 'E91F3D') { Fill $s $RED }                    # the lit card
    }
    foreach ($n in 'g4', 'g13') { $s = Find $sl $n; if ($s) { Ink $s $MUTE } }
    Walk $sl.Shapes { param($s) if ($s.Name -eq 'g23') { Fill $s $RED } }   # the empty circle on the lit card
    $s = Find $sl 'g30'; if ($s) { Walk $s.GroupItems { param($x) Ink $x $MUTE; Size $x 12 } }

    # 3. slide 7 - timeline: ink rings, red only on the last stop, hairline connectors
    $sl = $pres.Slides(7)
    $hues = @{ 'E8336A' = $INK; 'B5CF45' = $INK; '21C3D6' = $INK; 'F7C21C' = $INK; '7E57C2' = $RED; '6C4FBB' = $RED }
    Walk $sl.Shapes {
        param($s)
        if ($s.Name -like 'MF_*') { return }
        try { if ($s.Line.Visible) {
                $lh = '{0:X2}{1:X2}{2:X2}' -f ($s.Line.ForeColor.RGB -band 0xFF), (($s.Line.ForeColor.RGB -shr 8) -band 0xFF), (($s.Line.ForeColor.RGB -shr 16) -band 0xFF)
                if (Sat $s.Line.ForeColor.RGB) { if ($hues.ContainsKey($lh)) { Stroke $s $hues[$lh] } elseif ((Sat $s.Line.ForeColor.RGB) -gt 40) { Stroke $s $HAIR } }
            } } catch {}
        try { if ($s.Fill.Visible) {
                $fh = '{0:X2}{1:X2}{2:X2}' -f ($s.Fill.ForeColor.RGB -band 0xFF), (($s.Fill.ForeColor.RGB -shr 8) -band 0xFF), (($s.Fill.ForeColor.RGB -shr 16) -band 0xFF)
                if ($hues.ContainsKey($fh)) { Fill $s $hues[$fh] } elseif ((Sat $s.Fill.ForeColor.RGB) -gt 40) { Fill $s $INK }
            } } catch {}
        try { if ($s.HasTextFrame -and $s.TextFrame.HasText) {
                $c = $s.TextFrame.TextRange.Font.Color.RGB
                $th = '{0:X2}{1:X2}{2:X2}' -f ($c -band 0xFF), (($c -shr 8) -band 0xFF), (($c -shr 16) -band 0xFF)
                if ($hues.ContainsKey($th)) { Ink $s $hues[$th] } elseif ((Sat $c) -gt 40) { Ink $s $INK }
            } } catch {}
    }

    # 3b. slide 7 - hairline connectors, the last stop in red
    $sl = $pres.Slides(7)
    foreach ($s in $sl.Shapes) { if ($s.Type -eq 9) { Stroke $s $HAIR } }
    foreach ($s in $sl.Shapes) {
        if ($s.Type -ne 6 -or $s.Left -lt 700) { continue }
        Walk $s.GroupItems {
            param($x)
            try { if ($x.Fill.Visible -and (('{0:X2}{1:X2}{2:X2}' -f ($x.Fill.ForeColor.RGB -band 0xFF), (($x.Fill.ForeColor.RGB -shr 8) -band 0xFF), (($x.Fill.ForeColor.RGB -shr 16) -band 0xFF)) -eq $INK)) { Fill $x $RED } } catch {}
            try { if ($x.Line.Visible -and (('{0:X2}{1:X2}{2:X2}' -f ($x.Line.ForeColor.RGB -band 0xFF), (($x.Line.ForeColor.RGB -shr 8) -band 0xFF), (($x.Line.ForeColor.RGB -shr 16) -band 0xFF)) -eq $INK)) { Stroke $x $RED } } catch {}
            try { if ($x.HasTextFrame -and $x.TextFrame.HasText) {
                    $c = $x.TextFrame.TextRange.Font.Color.RGB
                    if ((('{0:X2}{1:X2}{2:X2}' -f ($c -band 0xFF), (($c -shr 8) -band 0xFF), (($c -shr 16) -band 0xFF)) -eq $INK) -and $x.TextFrame.TextRange.Font.Size -gt 20) { Ink $x $RED }
                } } catch {}
        }
    }

    # 4. slides 3 and 5 - one ink family instead of the recipe's colour wheel
    foreach ($i in 3, 5) {
        $sl = $pres.Slides($i)
        Walk $sl.Shapes {
            param($s)
            if ($s.Name -like 'MF_*') { return }
            if ($s.Type -eq 13) { return }
            try { if ($s.Fill.Visible -and (Sat $s.Fill.ForeColor.RGB) -gt 40) { Fill $s $INK } } catch {}
            try { if ($s.HasTextFrame -and $s.TextFrame.HasText -and (Sat $s.TextFrame.TextRange.Font.Color.RGB) -gt 40) { Ink $s $INK } } catch {}
        }
    }

    # 5. slide 12 - exact figures, both arrows up, before in stone and after in red
    $sl = $pres.Slides(12)
    $sl.FollowMasterBackground = 0; $sl.Background.Fill.Solid(); $sl.Background.Fill.ForeColor.RGB = (Bgr 'FFFFFF')
    foreach ($n in 's3', 's8') { $s = Find $sl $n; if ($s) { Fill $s $HAIR } }
    foreach ($n in 's4', 's9') { $s = Find $sl $n; if ($s) { Fill $s $STONE; $s.Flip(1) } }
    foreach ($n in 's5', 's10') { $s = Find $sl $n; if ($s) { Fill $s $RED } }
    $map = @{ 's6' = $V1; 's7' = $V2; 's11' = $V3; 's12' = $V4 }
    foreach ($n in $map.Keys) { $s = Find $sl $n; if ($s -and $map[$n]) { Says $s $map[$n] } }
    foreach ($n in 's6', 's11') { $s = Find $sl $n; if ($s) { Ink $s $MUTE } }
    foreach ($n in 's7', 's12') { $s = Find $sl $n; if ($s) { Ink $s $RED } }
    if ($Pair1) {
        foreach ($pair in @(@(60, $Pair1), @(525, $Pair2))) {
            $t = $sl.Shapes.AddTextbox(1, [single]$pair[0], [single]430, [single]380, [single]20)
            $t.TextFrame.WordWrap = -1; $t.TextFrame.MarginLeft = 0; $t.TextFrame.MarginTop = 0
            $r = $t.TextFrame.TextRange; $r.Text = $pair[1]; $r.Font.Name = 'Pretendard'; $r.Font.NameFarEast = 'Pretendard'
            $r.Font.Size = 14; $r.Font.Color.RGB = (Bgr $MUTE); $r.ParagraphFormat.Alignment = 2
            $t.Name = 'MF_pairlabel'
        }
    }

    # 6. (slide 13 is built on the master itself now - nothing to conform)

    # 7. the lead would sit on the cards of slide 5
    $sl = $pres.Slides(5); $s = Find $sl 'MF_lead'; if ($s) { $s.Delete() }

    $pres.SaveAs($Out)
    "conformed -> $Out"
} finally { $pres.Close(); $app.Quit() }
