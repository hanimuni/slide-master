# Screen 11 - three model cards built on the deck's own master (Pinterest rules), one card per model.
#   -Items 'number;head;body;case|...'  (three entries)   ASCII only: Korean arrives in the parameters.
param(
    [Parameter(Mandatory)][string]$Items,
    [Parameter(Mandatory)][string]$Out,
    [string]$Preview = '',
    [string]$Accent = '#E60023',
    [string]$Light = '#FFFFFF',
    [string]$Dark = '#262622',
    [string]$Ink = '#000000',
    [string]$Font = 'Pretendard',
    [string]$HeavyFont = 'Pretendard SemiBold',
    [switch]$Force
)
$Kicker = ''; $Title = ''; $Sub = ''; $Note = ''; $AccentDark = ''
. (Join-Path "$env:USERPROFILE\.claude\skills\pptx-com-effects\scripts" 'ppt_helpers.ps1')
Assert-Output @($Out, $Preview) $Force.IsPresent
. (Join-Path "$env:USERPROFILE\.claude\skills\pptx-com-effects\scripts" 'scene_helpers.ps1')

$CARD = '#F6F6F3'; $BODY = '#33332E'; $HAIR = '#DADAD3'
try {
    New-Deck $Light                      # New-Deck already adds slide 1 and sets $sl
    $rows = @($Items -split '\|' | Where-Object { $_ } | ForEach-Object { , @($_ -split ';') })
    $x = 56; $top = 152; $cw = 272; $ch = 268; $gap = 16; $pad = 24
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $r = $rows[$i]; $cx = $x + $i * ($cw + $gap); $tx = $cx + $pad; $tw = $cw - 2 * $pad
        $parts = @()
        $parts += (Box $cx $top $cw $ch $CARD 12)
        $parts += (Tx $r[0] 30 $Accent $tx ($top + 26) $tw -1 $HeavyFont 1 -0.6)
        $parts += (Tx $r[1] 21 $Ink $tx ($top + 74) $tw -1 $Font 1 -0.4)
        $parts += (Tx $r[2] 15 $BODY $tx ($top + 124) $tw 0 $Font 1 0 1.45)
        $parts += (Box $tx ($top + 196) $tw 0.75 $HAIR)
        $parts += (Tx $r[3] 14 $Accent $tx ($top + 212) $tw -1 $Font 1)
        $g = Grp $parts
        Anim $g 42 $(if ($i -eq 0) { 1 } else { 3 }) 0.45 $(if ($i -eq 0) { 0 } else { 0.15 })
    }
    Save-Deck $Out $Preview 3.5
    "saved $Out"
    Close-Deck
} catch { Close-Deck; throw }
