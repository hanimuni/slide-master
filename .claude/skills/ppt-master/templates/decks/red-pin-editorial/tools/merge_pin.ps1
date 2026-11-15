# Merge the built screens into one deck and lay the Pinterest-style master frame over them.
# ASCII only: every Korean string arrives as a parameter.
#   -Order   one entry per screen: 'file.pptx[#slide];section index;dark 0/1;frame letters'
#            letters: n nav chips, t title (+lead), s source, l footer line, f footer text, p page number, - none
#   -Titles / -Leads / -Sources   one entry per screen, '' = none
param(
    [Parameter(Mandatory)][string[]]$Order,
    [Parameter(Mandatory)][string]$Out,
    [string[]]$Titles = @(),
    [string[]]$Leads = @(),
    [string[]]$Sources = @(),
    [string[]]$Sections = @(),
    [string]$Footer = '',
    [string]$Wordmark = '',
    [string]$Video = '',
    [double]$Stay = 3.5,
    [int]$Height = 1080,
    [string]$Accent = '#E60023',
    [string]$Light = '#FFFFFF',
    [string]$Dark = '#262622',
    [string]$Ink = '#000000',
    [string]$Font = 'Pretendard'
)
$AccentDark = ''; $HeavyFont = ''; $Note = ''; $Kicker = ''; $Title = ''
$sk = "$env:USERPROFILE\.claude\skills\pptx-com-effects\scripts"
. "$sk\ppt_helpers.ps1"
. "$sk\scene_helpers.ps1"

$CARD = '#F6F6F3'; $MUTE = '#62625B'; $ASH = '#91918C'; $HAIR = '#DADAD3'

function Frame([int]$sec, [bool]$onDark, [int]$no, [string]$show, [string]$ttl, [string]$lead, [string]$src) {
    $mx = 56; $right = $W - $mx; $made = @()
    $fg = $(if ($onDark) { '#FFFFFF' } else { $Ink })
    $mute = $(if ($onDark) { Mix $Dark '#FFFFFF' 0.55 } else { $MUTE })
    $ash = $(if ($onDark) { Mix $Dark '#FFFFFF' 0.40 } else { $ASH })
    $chipOff = $(if ($onDark) { Mix $Dark '#FFFFFF' 0.12 } else { $CARD })
    $chipOn = $(if ($onDark) { '#FFFFFF' } else { $Ink })
    $chipOnText = $(if ($onDark) { $Dark } else { '#FFFFFF' })
    if ($Wordmark -and $show -match 'n') {
        $made += , @((Tx $Wordmark 13 $Accent $mx 30 240 -1 $Font 1 -0.3), 'MF_mark')
    }
    if ($show -match 'n' -and $Sections.Count) {
        $wds = @(); foreach ($s in $Sections) { $wds += [math]::Round((Wd $s 11), 0) }
        $gap = 6; $total = 0; foreach ($w in $wds) { $total += $w + $gap }
        $x = $right - ($total - $gap)
        for ($i = 0; $i -lt $Sections.Count; $i++) {
            $on = ($i -eq $sec)
            $pair = Pill $x 28 $wds[$i] 22 $(if ($on) { $chipOn } else { $chipOff }) $Sections[$i] 11 $(if ($on) { $chipOnText } else { $mute })
            $made += , @(($sl.Shapes($pair[0])), "MF_chipb$i"); $made += , @(($sl.Shapes($pair[1])), "MF_chipt$i")
            $x += $wds[$i] + $gap
        }
    }
    if ($ttl -and $show -match 't') {
        $made += , @((Tx $ttl 28 $fg $mx 62 ($right - $mx - 40) -1 $Font 1 -0.9), 'MF_title')
        if ($lead) { $made += , @((Tx $lead 19 $(if ($onDark) { $mute } else { '#33332E' }) $mx 102 ($right - $mx - 40) 0 $Font 1), 'MF_lead') }
    }
    if ($src -and $show -match 's') { $made += , @((Tx $src 10 $ash $mx 488 ($right - $mx) 0 $Font 3), 'MF_src') }
    if ($show -match 'l') { $made += , @((Box $mx 506 ($right - $mx) 0.75 $(if ($onDark) { Mix $Dark '#FFFFFF' 0.22 } else { $HAIR })), 'MF_line') }
    if ($Footer -and $show -match 'f') { $made += , @((Tx $Footer 10.5 $mute $mx 514 500), 'MF_foot') }
    if ($show -match 'p') { $made += , @((Tx ('{0:00} / {1}' -f $no, $Order.Count) 10.5 $mute ($right - 100) 514 100 0 $Font 3), 'MF_page') }
    foreach ($m in $made) { $m[0].Name = $m[1] }
}

try {
    New-Deck $Light; $marks = @(); $screen = 0
    foreach ($entry in $Order) {
        $spec, $sec, $dk, $frame = $entry -split ';'   # NOT $dark: PowerShell is case-insensitive and that would overwrite $Dark
        $file, $one = $spec -split '#'
        $at = $pres.Slides.Count; $screen++
        if ($one) { [void]$pres.Slides.InsertFromFile($file, $at, [int]$one, [int]$one) } else { [void]$pres.Slides.InsertFromFile($file, $at) }
        $src0 = $app.Presentations.Open($file, -1, 0, 0); $from = $(if ($one) { [int]$one } else { 1 })
        for ($q = $at + 1; $q -le $pres.Slides.Count; $q++) {
            $s0 = $src0.Slides($from + $q - $at - 1)
            $d0 = $pres.Slides($q); $d0.FollowMasterBackground = 0; $d0.Background.Fill.Solid()
            $d0.Background.Fill.ForeColor.RGB = $s0.Background.Fill.ForeColor.RGB
        }
        $src0.Close()
        $first = $pres.Slides($at + 1); $first.SlideShowTransition.EntryEffect = 3849; $first.SlideShowTransition.Duration = 0.6
        $t0 = $(if ($screen -le $Titles.Count) { $Titles[$screen - 1] } else { '' })
        $l0 = $(if ($screen -le $Leads.Count) { $Leads[$screen - 1] } else { '' })
        $v0 = $(if ($screen -le $Sources.Count) { $Sources[$screen - 1] } else { '' })
        if ($frame -ne '-') {
            for ($q = $at + 1; $q -le $pres.Slides.Count; $q++) {
                $script:sl = $pres.Slides($q)
                $isDark = ($dk -eq '1')
                if ($dk -eq 'a') {                                # read the slide's own background brightness
                    $c = $sl.Background.Fill.ForeColor.RGB
                    $lum = 0.299 * ($c -band 0xFF) + 0.587 * (($c -shr 8) -band 0xFF) + 0.114 * (($c -shr 16) -band 0xFF)
                    $isDark = ($lum -lt 128)
                }
                Frame ([int]$sec) $isDark $screen $frame $t0 $l0 $v0
            }
        }
        $marks += "$screen`t$($at + 1)`t$($pres.Slides.Count - $at)`t$(Split-Path $file -Leaf)"
    }
    $pres.Slides(1).Delete()
    $pres.SaveAs($Out); Set-Content -Path "$Out.screens.txt" -Value $marks -Encoding utf8
    if ($Video) {
        if (Test-Path $Video) { Remove-Item $Video }
        $pres.CreateVideo($Video, $true, $Stay, $Height, 30, 85)
        while ($pres.CreateVideoStatus -in 1, 2) { Start-Sleep -Seconds 3 }
        if ($pres.CreateVideoStatus -ne 3) { throw "video export failed, status $($pres.CreateVideoStatus)" }
    }
    "saved $Out ($($pres.Slides.Count) slides, $($Order.Count) screens)"
    Close-Deck
} catch { Close-Deck; throw }
