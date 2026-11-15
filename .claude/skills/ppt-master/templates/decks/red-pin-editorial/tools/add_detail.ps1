# Add a click-to-open detail card to slides: a red pill opens a white modal card over a scrim,
# clicking the card closes it again. One slide, trigger animations only, so merging keeps them.
#   -Cards 'slide;pillX;pillY;title;line//line//line'  (one entry per card)
# ASCII only: Korean arrives in the parameters.
param(
    [Parameter(Mandatory)][string]$Deck,
    [Parameter(Mandatory)][string]$Out,
    [Parameter(Mandatory)][string[]]$Cards,
    [string]$PillText = '+ more'
)
$ErrorActionPreference = 'Stop'
$RED = 'E60023'; $INK = '262622'; $MUTE = '62625B'
function Bgr([string]$hex) { $h = $hex.TrimStart('#'); [Convert]::ToInt32($h.Substring(0, 2), 16) + [Convert]::ToInt32($h.Substring(2, 2), 16) * 256 + [Convert]::ToInt32($h.Substring(4, 2), 16) * 65536 }
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Open($Deck, -1, 0, 0)
try {
    foreach ($spec in $Cards) {
        $f = $spec -split ';'
        $i = [int]$f[0]; $px = [double]$f[1]; $py = [double]$f[2]; $head = $f[3]; $body = $f[4]
        $sl = $pres.Slides($i)

        $pill = $sl.Shapes.AddShape(5, [single]$px, [single]$py, [single]96, [single]26)      # rounded rectangle, pill
        $pill.Adjustments.Item(1) = 0.5
        $pill.Line.Visible = 0; $pill.Fill.Solid(); $pill.Fill.ForeColor.RGB = (Bgr $RED)
        $pill.Shadow.Visible = 0
        $r = $pill.TextFrame.TextRange; $r.Text = $PillText; $r.Font.Size = 12; $r.Font.Bold = -1
        $r.Font.Name = 'Pretendard'; $r.Font.NameFarEast = 'Pretendard'; $r.Font.Color.RGB = (Bgr 'FFFFFF')
        $pill.Name = "FX_pill$i"

        $scrim = $sl.Shapes.AddShape(1, 0, 0, 960, 540)
        $scrim.Line.Visible = 0; $scrim.Fill.Solid(); $scrim.Fill.ForeColor.RGB = (Bgr '000000')
        $scrim.Fill.Transparency = 0.5; $scrim.Shadow.Visible = 0; $scrim.Name = "FX_scrim$i"

        $card = $sl.Shapes.AddShape(5, 200, 110, 560, 320)
        $card.Adjustments.Item(1) = [single](24 / 320)
        $card.Line.Visible = 0; $card.Fill.Solid(); $card.Fill.ForeColor.RGB = (Bgr 'FFFFFF')
        $sh = $card.Shadow; $sh.Visible = -1; $sh.ForeColor.RGB = (Bgr '000000'); $sh.Transparency = 0.8; $sh.Blur = 12; $sh.OffsetX = 0; $sh.OffsetY = 4
        $card.Name = "FX_card$i"

        $t1 = $sl.Shapes.AddTextbox(1, 240, 146, 480, 30)
        $t1.TextFrame.MarginLeft = 0; $t1.TextFrame.MarginTop = 0; $t1.TextFrame.WordWrap = -1
        $r1 = $t1.TextFrame.TextRange; $r1.Text = $head; $r1.Font.Size = 22; $r1.Font.Bold = -1
        $r1.Font.Name = 'Pretendard'; $r1.Font.NameFarEast = 'Pretendard'; $r1.Font.Color.RGB = (Bgr $INK)
        $t1.Name = "FX_head$i"

        $t2 = $sl.Shapes.AddTextbox(1, 240, 196, 480, 200)
        $t2.TextFrame.MarginLeft = 0; $t2.TextFrame.MarginTop = 0; $t2.TextFrame.WordWrap = -1; $t2.TextFrame.AutoSize = 1
        $r2 = $t2.TextFrame.TextRange; $r2.Text = ($body -replace '//', "`r"); $r2.Font.Size = 16
        $r2.Font.Name = 'Pretendard'; $r2.Font.NameFarEast = 'Pretendard'; $r2.Font.Color.RGB = (Bgr '33332E')
        $r2.ParagraphFormat.SpaceWithin = 1.35
        $t2.Name = "FX_body$i"

        $close = $sl.Shapes.AddTextbox(1, 240, 392, 480, 20)
        $close.TextFrame.MarginLeft = 0; $close.TextFrame.MarginTop = 0
        $rc = $close.TextFrame.TextRange; $rc.Text = 'x'; $rc.Font.Size = 12
        $rc.Font.Name = 'Pretendard'; $rc.Font.NameFarEast = 'Pretendard'; $rc.Font.Color.RGB = (Bgr $MUTE)
        $rc.ParagraphFormat.Alignment = 3
        $close.Name = "FX_close$i"

        $grp = $sl.Shapes.Range(@("FX_scrim$i", "FX_card$i", "FX_head$i", "FX_body$i", "FX_close$i")).Group()
        $grp.Name = "FX_modal$i"

        $seq = $sl.TimeLine.InteractiveSequences.Add()
        $enter = $seq.AddEffect($grp, 10, 0, 4)                 # 10 = fade, 4 = on shape click
        $enter.Timing.TriggerShape = $pill
        $enter.Timing.Duration = 0.3
        $seq2 = $sl.TimeLine.InteractiveSequences.Add()
        $exit = $seq2.AddEffect($grp, 10, 0, 4)
        $exit.Exit = -1
        $exit.Timing.TriggerShape = $grp
        $exit.Timing.Duration = 0.3

        $sl.SlideShowTransition.AdvanceOnTime = 0               # let people read
    }
    $pres.SaveAs($Out)
    "detail cards on $($Cards.Count) slides -> $Out"
} finally { $pres.Close(); $app.Quit() }
