# Merge the screens in order and lay the creative-yellow-blob master chrome over the recipe scenes.
# deck_merge.ps1 hard-codes a 56pt margin and its own footer places; this design system uses 72pt (96px on the
# 1280x720 authoring canvas), so the skill's frame would sit out of line with the body pages. Same idea, this grid.
#   -Order entry: 'file[#slide];nav(-1 = no chrome);pageNo;source text'
#   nav 0/1/2 lights one of the three sections; -1 leaves the screen bare (cover, closing) or means the screen
#   already carries the frame itself (the SVG-authored body pages).
# Every slide of a screen gets the same shape NAMES so Morph keeps the chrome still between steps.
# ASCII only: PowerShell 5.1 reads a BOM-less file as ANSI, so Korean text comes in through parameters.
param(
    [Parameter(Mandatory)][string[]]$Order,
    [Parameter(Mandatory)][string]$Out,
    [Parameter(Mandatory)][string[]]$Sections,
    [string]$Video = '',
    [double]$Stay = 4.0,
    [int]$Pages = 11,
    [string]$Accent = '#F9DB2F',
    [string]$Ink = '#404040',
    [string]$Mute = '#A2A2A2',
    [string]$Rule = '#EDEDED',
    [string]$Light = '#FFF9DB',
    [string]$Dark = '#404040',
    [string]$Font = 'Pretendard'
)
$ErrorActionPreference = 'Stop'
$AccentDark = ''; $HeavyFont = ''      # scene_helpers mixes its palette from these at dot-source time
$sk = "$env:USERPROFILE\.claude\skills\pptx-com-effects\scripts"
. "$sk\ppt_helpers.ps1"
. "$sk\scene_helpers.ps1"

# 1280x720 px design grid -> 960x540 pt slide  (x0.75)
$MX = 72.0; $RIGHT = 888.0            # 96 / 1184 px
$NAVY = 24.0; $NAVBAR = 46.5          # nav text top / underline  (40 / 62 px)
$NAVX = @(678.75, 757.5, 825.0)       # 905 / 1010 / 1100 px
$NAVW = @(62.25, 51.0, 63.0)          # 83 / 68 / 84 px
$LINEY = 477.0                        # 636 px
$FOOTY = 490.0                        # 672 px baseline zone

function Chrome([int]$nav, [int]$no, [string]$src) {
    $made = @()
    for ($i = 0; $i -lt 3; $i++) {
        $on = ($i -eq $nav)
        $made += , @((Tx $Sections[$i] 11.25 $(if ($on) { $Ink } else { $Mute }) $NAVX[$i] $NAVY 120 $(if ($on) { -1 } else { 0 }) $Font 1), "MF_nav$i")
        if ($on) { $made += , @((Box $NAVX[$i] $NAVBAR $NAVW[$i] 2.25 $Accent), 'MF_navbar') }
    }
    $made += , @((Box $MX $LINEY ($RIGHT - $MX) 0.75 $Rule), 'MF_line')
    if ($src) { $made += , @((Tx $src 13.5 $Mute $MX $FOOTY 560 0 $Font 1), 'MF_foot') }
    $made += , @((Tx ('{0:00} / {1}' -f $no, $Pages) 13.5 $Mute ($RIGHT - 120) $FOOTY 120 0 $Font 3), 'MF_page')
    foreach ($m in $made) { $m[0].Name = $m[1] }
}

$pres = $null
try {
    New-Deck '#FFFFFF'
    $marks = @()
    foreach ($entry in $Order) {
        $spec, $nav, $no, $src = $entry -split ';'
        $file, $one = $spec -split '#'                       # 'deck.pptx#3' = just slide 3 of that file
        $at = $pres.Slides.Count
        $path = (Resolve-Path $file).Path
        if ($one) { [void]$pres.Slides.InsertFromFile($path, $at, [int]$one, [int]$one) }
        else { [void]$pres.Slides.InsertFromFile($path, $at) }
        # InsertFromFile drops each slide's own background: copy it back from the source.
        $srcPres = $app.Presentations.Open($path, -1, 0, 0)
        $from = $(if ($one) { [int]$one } else { 1 })
        for ($q = $at + 1; $q -le $pres.Slides.Count; $q++) {
            $s0 = $srcPres.Slides($from + $q - $at - 1); $d0 = $pres.Slides($q)
            $d0.FollowMasterBackground = 0
            if ($s0.Background.Fill.Type -eq 1) {
                $d0.Background.Fill.Solid(); $d0.Background.Fill.ForeColor.RGB = $s0.Background.Fill.ForeColor.RGB
            }
        }
        $srcPres.Close()
        if ([int]$nav -ge 0) {
            for ($q = $at + 1; $q -le $pres.Slides.Count; $q++) { $script:sl = $pres.Slides($q); Chrome ([int]$nav) ([int]$no) $src }
        }
        $marks += ('{0}|{1}|{2}' -f $no, ($at + 1), ($pres.Slides.Count - $at))
    }
    $pres.Slides(1).Delete()
    $pres.SaveAs($Out)
    Set-Content -Path "$Out.screens.txt" -Value $marks -Encoding utf8
    Write-Host "merged $($Order.Count) screens -> $($pres.Slides.Count) slides"
    if ($Video) {
        if (Test-Path $Video) { Remove-Item $Video -Force }
        $pres.CreateVideo($Video, $true, $Stay, 1080, 30, 85)
        while ($pres.CreateVideoStatus -in 1, 2) { Start-Sleep -Seconds 3 }
        if ($pres.CreateVideoStatus -ne 3) { throw "video export failed, status $($pres.CreateVideoStatus)" }
        Write-Host "video -> $Video"
    }
}
finally {
    if ($pres) { try { $pres.Close() } catch {} }
    try { $app.Quit() } catch {}
}
