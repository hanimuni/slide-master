# red-pin-editorial / tools

이 디자인 시스템 하나에만 딸린 **손으로 돌리는** PowerShell 도구다. 파이프라인의 어떤 단계도 이것을 부르지 않고,
`layouts_index` · `decks_index` · Step 3도 이 폴더를 읽지 않는다.

쓰임새는 하나다 — [`pptx-com-effects`](https://github.com/hanimuni/slide-effects-skills) 카탈로그 레시피로 만든 **움직이는 장면**을
이 스펙의 색·서체·크롬으로 끌어내리는 것. SVG 로스터는 정지 화면만 담으므로, 발표용 모션이 필요하면 이쪽을 쓴다.

> 전제: Windows + 데스크톱 PowerPoint. 모든 스크립트는 **ASCII 전용**이고 한글은 전부 **매개변수로** 받는다
> (PowerShell 5.1은 BOM 없는 파일을 ANSI로 읽는다). 빌드 하나에 프로세스 하나를 쓴다.

| 스크립트 | 하는 일 | 재사용성 |
|---|---|---|
| `merge_pin.ps1` | 장면 pptx들을 화면 순서대로 합치고 **마스터 크롬**(워드마크·알약 내비·제목·거버닝 메시지·출처·푸터선·쪽번호)을 얹는다. 슬라이드 배경 밝기를 읽어 어두운 판에서 칩 색을 자동으로 뒤집는다(`;a`) | **그대로 재사용** |
| `conform.ps1` | 레시피가 하드코딩한 색·그림자·작은 글자·반올림한 수치를 이 스펙 값으로 교정한다 | **예시로 보고 고쳐 쓴다** — 슬라이드 번호와 도형 이름이 원본 덱(그냥드림 15화면) 기준이다. 규칙(그림자 제거 · 채도 높은 면은 먹색 · 강조는 한 곳 · 정확한 수치 표기)만 가져가고 대상은 새로 지정할 것 |
| `add_detail.ps1` | 화면의 빨간 알약을 누르면 모달 카드가 열리고 카드를 누르면 닫히는 **트리거 애니메이션**을 넣는다. 한 슬라이드 안에서 끝나므로 `InsertFromFile` 합치기에도 살아남는다 | **그대로 재사용** |
| `s11_models.ps1` | 번호 카드 3장 페이지(05 로스터의 PPTX판)를 마스터 규격으로 직접 그린다 | **그대로 재사용** |
| `shots.ps1` | 덱의 전 슬라이드를 PNG로 내보낸다(검수용) | 범용 |
| `dump.ps1` | 슬라이드의 모든 도형을 이름·좌표·색·글자 크기로 찍는다. conform 규칙을 쓰기 전에 먼저 돌린다 | 범용 |
| `video.ps1` | 슬라이드쇼를 mp4로 내보낸다 | 범용 |

## 검수에서 알아 둘 것

- **클릭 모달은 슬라이드쇼에서만 동작한다.** mp4·PDF에는 빨간 알약만 남는다.
  `Slide.Export` PNG에는 **카드가 열린 상태로 보이므로** 카드 검수는 PNG로, 본화면 검수는 mp4로 한다.
- 레시피가 애니메이션으로 시작하는 장면(표지의 글자 구멍 등)은 편집 화면에서 빈 화면으로 보인다. 영상에서 확인한다.
- `$dark` 같은 지역 변수는 색 매개변수 `$Dark`를 덮어쓴다(PowerShell은 대소문자를 구분하지 않는다).
  `ConvertTo-Bgr`에서 `Substring` 오류가 나면 거의 이 문제다.

## 쓰는 순서

```powershell
# 1. 장면을 카탈로그 레시피로 빌드 (pptx-com-effects, 빌드마다 프로세스 하나)
# 2. 합치면서 크롬 얹기
& .\merge_pin.ps1 -Order 'parts\s01.pptx;0;0;-','parts\s02.pptx;0;0;ntslfp' -Titles '','제목' -Leads '','거버닝 메시지' `
                  -Sources '','출처' -Sections '제도','확대','성과','더 가까이' -Footer '덱 이름' -Wordmark '브랜드' -Out out\v1.pptx
# 3. 색·크기 교정 (대상 슬라이드는 덱마다 다시 지정)
& .\conform.ps1 -Deck out\v1.pptx -Out out\v2.pptx
# 4. 클릭 상세 카드
& .\add_detail.ps1 -Deck out\v2.pptx -Out out\v3.pptx -Cards '5;808;64;제목;줄//줄' -PillText '+ 자세히'
# 5. 검수
& .\shots.ps1 -Deck out\v3.pptx -OutDir previews ; & .\video.ps1 -Deck out\v3.pptx -Out out\v3.mp4
```

`-Order` 항목은 `파일[#슬라이드];구역 번호;어두움 0/1/a;크롬 글자`다. 크롬 글자 — `n` 내비 · `t` 제목(+거버닝) · `s` 출처 · `l` 푸터선 · `f` 푸터 글 · `p` 쪽번호 · `-` 없음.
