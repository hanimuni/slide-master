# creative-yellow-blob — tools

Four tools for the case this template was built for: a deck whose body pages come from
`svg_to_pptx` while some screens are catalogue scenes built by the `pptx-com-effects`
skill. The scenes arrive with their own palette and their own grid, so they have to be
forced onto [`../templates/design_spec.md`](../templates/design_spec.md) before they can
sit in the same deck.

They are not part of the SVG pipeline and no pipeline step calls them. Run them by hand.

| File | What it does | Tied to this template? |
|---|---|---|
| `apply_palette.ps1` | Maps every fill, line and glyph of a built scene onto the 11-colour palette (dark fill → `#F2F2F2`, white or yellow text → `#404040`, dark line → `#D9D9D9`, non-white background → `#FFFFFF`). Reports what it changed. | No — takes `-Ink` / `-Card` / `-Rule` |
| `apply_chrome.ps1` | Merges screens in order and lays the §VI-b chrome (section nav, footer rule, source, page number) over the scene screens on the 72 pt grid. Copies each slide's own background back, which `InsertFromFile` drops. | Yes — 72 pt grid, nav at x 905/1010/1100 px |
| `square_crop.py` | Cuts a square photo whose subject stays inside the circle a round mask inscribes. | No |
| `set_transitions.py` | Writes `<p:transition>` by element name and leaves Morph slides alone. | No |
| `run_utf8.ps1` | Launcher: reads a caller script as UTF-8 and runs it, so Korean strings survive. | No |

## Why the launcher

PowerShell 5.1 reads a BOM-less file as ANSI, so a `.ps1` containing Korean dies with a
parser error; adding a BOM makes the watermark hook reject every edit. So the tools here
are **ASCII only** and Korean reaches them as parameters, from a caller script that
`run_utf8.ps1` reads as UTF-8:

```powershell
# call_deck.ps1 — UTF-8, no BOM
param([Parameter(Mandatory)][string]$Root)
& "$Root\apply_chrome.ps1" -Order $order -Sections '왜 바뀌었나', '언제 쓰나' -Out out.pptx
```

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File run_utf8.ps1 -Script call_deck.ps1 -Root <this folder>
```

`$PSScriptRoot` is empty inside the script block, so the path always comes in as `-Root`.

## Order that worked

1. Build each scene with the skill's recipe, passing
   `-Accent '#F9DB2F' -Light '#FFF9DB' -Ink '#404040' -Font 'Pretendard' -HeavyFont 'Pretendard Black'`.
   Prefer a recipe whose script starts `New-Deck $Light`; a dark-page recipe cannot be
   recoloured into this template, only rebuilt.
2. `apply_palette.ps1` on every scene.
3. `square_crop.py` for any photo going into a circle, then rebuild that scene.
4. `apply_chrome.ps1` to merge; entries are `'file[#slide];nav(-1 = no chrome);pageNo;source'`.
5. Move each recipe's title onto the body grid (x 96 px, y 104 px, 36 pt ExtraBold).
6. `set_transitions.py --push <section starts>`.
7. Export the video, then read the frames — a still PNG shows a scene's **start** state,
   so layout is checked on PNGs and motion only on the mp4.

## One caveat

`apply_palette.ps1` works on solid fills. A gradient-filled shape keeps its gradient and
only its fore colour is read, so cards that come out mid-grey have to be set to solid
afterwards.
