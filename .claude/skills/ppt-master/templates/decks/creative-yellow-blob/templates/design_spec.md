---
deck_id: creative-yellow-blob
kind: deck
native_structure_mode: structured
summary: 흰 바탕 · 단색 노랑 강조 · 유기적 블롭 장식 — 창의 프로젝트 제안, 브랜드/서비스 소개, 밝고 가벼운 성과 보고
canvas_format: ppt169
page_count: 8
primary_color: "#F9DB2F"
---

# Creative Yellow Blob Deck — Design Specification

> 역설계 출처: "Creative project — PowerPoint Template" 미리보기 시트(JPEG 1173×2000, 19장).
> 전수 측정 기록은 같은 폴더의 [`design.md`](./design.md) / [`design.json`](./design.json)에 있다.
> **그 두 문서는 1920×1080 기준**이고, **이 스펙과 SVG 로스터는 저장소 표준인 1280×720 기준**이다.
> 변환 계수 **×0.6667** (px), 폰트는 pt 유지(1280 캔버스에서 1px = 0.75pt).

---

## I. Template Overview

| Property | Description |
| --- | --- |
| **Template Name** | creative-yellow-blob |
| **Display Name** | Creative Yellow Blob Deck |
| **Use Cases** | 창의 프로젝트 제안, 서비스·브랜드 소개, 밝은 톤의 성과 보고, 교육·워크숍 |
| **Design Tone** | 밝고 가벼움. 색은 면적이 아니라 위치로 일한다 — 화면 대부분은 비우고 노랑은 한 곳에만 |
| **Theme Mode** | Light only — 흰 캔버스 고정 |

**Anti-mood**: "무채색 컨설팅 그리드", "다색 카테고리 팔레트", "어두운 테크 키노트", "가장자리까지 꽉 찬 정보 밀도".

**Litmus test**: 노랑을 전부 회색으로 바꿔도 위계가 유지되는가. 유지되면 통과 — 노랑이 위계를 만드는 게 아니라 **위치와 여백**이 만들어야 한다.

---

## II. Canvas Specification

| Property | Value |
| --- | --- |
| **Format** | Standard 16:9 (`ppt169`) |
| **Dimensions** | 1280 × 720 px |
| **viewBox** | `0 0 1280 720` |
| **좌우 여백** | 96px (1920 기준 144 × 0.6667) |
| **상하 여백** | 80px |
| **콘텐츠 폭** | 1088px (96 ~ 1184) |
| **Footer chrome** | 레퍼런스에는 **없음**. 보고용 덱에 한해 §VI-b의 고정 크롬을 켠다(전 페이지 동일 좌표) |

스페이싱 베이스 **8px**(1920 기준) → 1280에서 **5.33px**. 실무상 **6px 그리드**로 반올림해 쓴다.

---

## III. Color Scheme — LOCKED

| Role | HEX | Token | Purpose |
| --- | --- | --- | --- |
| Primary | `#F9DB2F` | `--primary` | 유일한 강조 — 카드 면, 아이콘 원, 막대, 밑줄 |
| Tint light | `#FFF9DB` | `--tint-light` | 배경 장식 그라데이션 밝은 끝 |
| Tint deep | `#FCF1AF` | `--tint-deep` | 배경 장식 그라데이션 짙은 끝 |
| Canvas | `#FFFFFF` | `--canvas` | 바탕 |
| Surface float | `#FFFFFF` | `--surface` | 떠 있는 흰 원·흰 카드 |
| Ink | `#404040` | `--ink` | 제목 |
| Ink body | `#707070` | `--ink-body` | 본문 |
| Ink muted | `#A2A2A2` | `--ink-muted` | 캡션·축 라벨 |
| On primary | `#404040` | `--on-primary` | 노란 면 위 글자 — **원본은 흰색이나 대비 1.38:1로 판독 불가하여 교체** |
| Rule grey | `#D9D9D9` | `--rule` | 가는 링·구분선 |
| Chart secondary | `#595959` | `--chart-2` | 차트 2계열 |

**금지**: 위 11개 외 HEX 금지. 두 번째 강조색 금지.

### 대비 — 레퍼런스에서 의도적으로 벗어난 지점

`#F9DB2F`의 상대휘도는 0.710이다. 여기서 나오는 대비비:

| 조합 | 대비비 | 판정 |
|---|---|---|
| `#F9DB2F` 면 + `#FFFFFF` 글자 | **1.38 : 1** | 판독 불가 — 원본이 쓰는 조합 |
| `#FFFFFF` 바탕 + `#F9DB2F` 글자 | **1.38 : 1** | 판독 불가 — 원본이 라벨에 쓰는 조합 |
| `#F9DB2F` 면 + `#404040` 글자 | **7.50 : 1** | 양호 — **이 템플릿의 규칙** |
| `#FFFFFF` 바탕 + `#404040` 글자 | 10.4 : 1 | 양호 |

따라서 **`--primary`는 면 색 전용이고 글자색으로 쓰지 않는다.** 노란 면 위의 글자는 흰색이 아니라 `#404040`이다. 원본의 실제 사용은 [`design.md`](./design.md)에 측정값 그대로 기록돼 있고, 이 절이 그에 대한 적용 단계의 수정이다.

---

## IV. Typography — install-local Pretendard lock

원본 추정 서체는 Montserrat(확신도 중간)이나, 저장소 표준 폰트 정책에 따라 **Pretendard**로 고정한다.
스택: `Pretendard, "Malgun Gothic", sans-serif`. 중간 굵기는 설치된 패밀리명(`"Pretendard SemiBold"` 등)으로 지정한다.

### 적용 스케일 (레퍼런스 원값과 다름 — 의도된 조정)

원본 본문은 **10pt**로 측정됐다. 이는 더미 텍스트용 장식 크기이고, 이 저장소의 본문 최소 18pt 규칙과 투사 가독성을 모두 위반한다. **본문 계열만 상향**하고 제목 계열은 원본 비례를 유지한다.

| Token | 원본(측정) | **적용** | px @1280 | Weight | 행간 | 용도 |
|---|---|---|---|---|---|---|
| `display` | 54pt | 54pt | 72 | ExtraBold | 1.15 | 표지 제목 |
| `h1_section` | 56pt | 48pt | 64 | ExtraBold | 1.15 | 간지 제목 |
| `h2_page` | 40pt | 36pt | 48 | ExtraBold | 1.20 | 본문 페이지 제목 |
| `governing` | — | 24pt | 32 | SemiBold | 1.35 | **신설** — 제목 아래 한 줄 요지 |
| `kicker` | 14pt | 14pt | 19 | Regular +0.25em | 1.2 | 대문자 키커 |
| `label` | 20pt | 20pt | 27 | Bold | 1.3 | 카드 제목 |
| `body` | 10pt | **18pt** | 24 | Regular | **1.6** | 본문 |
| `caption` | 9pt | **15pt** | 20 | Regular | 1.5 | 캡션·출처 |
| `num_display` | 36pt | 36pt | 48 | ExtraBold | 1.0 | 목차 번호 |
| `num_badge` | 28pt | 28pt | 37 | Bold | 1.0 | 원 안 번호 |

행간은 원본 1.7 → **1.6**. 글자가 커진 만큼 줄간격 배수를 낮춰 블록 높이를 유지한다.

---

## V. Layout Grid

| 항목 | 1280 기준 |
|---|---|
| 좌우 여백 | 96 |
| 상단 여백 | 80 |
| 제목 영역 | x96 y80 w1088 h107 |
| 강조 밑줄 | **80 × 5**, 제목 하단 +11 |
| 콘텐츠 영역 | x96 y213 w1088 h427 |
| N-up 피치 | 3-up 380, 4-up 300 (x=640 기준 좌우 대칭) |
| 카드 반경 | 24 |
| 사진 반경 | 27 |
| 알약 반경 | 999 |

---

## VI. Signature Elements (필수 — 이게 없으면 이 템플릿이 아니다)

1. **경계를 넘는 틴트 장식** — 페이지마다 `--tint-light`→`--tint-deep` 그라데이션 원/블롭을 2~5개. **최소 2개는 캔버스 밖으로 잘린다.** 글자 뒤에는 두지 않는다.
2. **강조 밑줄** — 좌측 정렬 제목 아래 `80×5` `--primary` 사각. 중앙 정렬 제목에는 밑줄 대신 제목 뒤 틴트 원.
3. **떠 있는 흰 원** — `--surface` + 드롭섀도. 깊이는 그라데이션이 아니라 이 요소로 만든다.
4. **노란 면 + 어두운 글자** — 본문 덩어리는 `--primary` 라운드 카드(r=24) 안에 `#404040`으로.
5. **한 항목만 강조** — N-up에서 강조할 하나만 `--primary` 채움, 나머지는 흰 원.

**효과**
| Token | 값 |
|---|---|
| `shadow-float` | `0 5px 16px rgba(0,0,0,0.10)` |
| `shadow-card` | `0 8px 21px rgba(0,0,0,0.08)` |
| `tint-gradient` | 135° `#FFF9DB` → `#FCF1AF` |

---

## VI-b. Report Chrome (옵션 — 레퍼런스에 없는 추가분)

레퍼런스 19장에는 머리글·바닥글·쪽번호가 전혀 없다(측정). 하지만 여러 부로 나뉜 보고용 덱은
"지금 어느 부인지"와 출처를 화면마다 보여야 하므로, **이 절을 켤 때만** 아래 크롬을 쓴다.
켜면 **모든 본문 화면에 같은 좌표로** 들어간다 — 일부만 넣는 것은 금지.

| 요소 | 좌표(1280×720 px) | 서식 |
|---|---|---|
| 내비 항목 ×3 | 우측 정렬 블록, baseline y=46, x=905 / 1010 / 1100 | 15px, 비활성 `--ink-muted`, 활성 `--ink` SemiBold |
| 내비 활성 밑줄 | 활성 항목 x, y=62, h=3, w=항목 폭 | `--primary` |
| 키커(부 라벨) | x=96 baseline y=100 | 19px Regular, letter-spacing 2, `--ink-muted` |
| 제목 | x=96 baseline y=152 | 48px ExtraBold `--ink` |
| 강조 밑줄 | x=96 y=176 80×5 | `--primary` (§VI-2와 동일 규격) |
| 지배 메시지 | x=96 baseline y=228 | 32px SemiBold `--ink` |
| 본문 영역 | y 256 ~ 620 | — |
| 푸터 선 | x 96→1184, y=636, 1px | `#EDEDED` |
| 출처 | x=96 baseline y=672 | 18px `--ink-muted` |
| 쪽번호 | 우측 정렬 x=1184 baseline y=672 | 18px `--ink-muted`, `02 / 11` 형식 |

**크롬을 얹지 않는 화면**: 표지, 간지, 마무리. 이 세 유형은 §VII 로스터 그대로 비워 둔다.
노란 면 위에 크롬이 올라가지 않도록 틴트 장식은 y<40 / y>640 구역을 피한다.

---

## VII. Page Roster

| # | File | Page type | 용도 |
|---|---|---|---|
| 01 | `01_cover.svg` | cover | 표지 — 우측 대형 블롭 + 좌측 1/3 제목 |
| 02 | `02_toc.svg` | toc | 목차 — 중앙 제목 + 2×2 번호 항목 |
| 03 | `03_section.svg` | section | 간지 — 큰 제목 + 전폭 띠 |
| 04 | `04_text_media.svg` | content | 제목+본문 / 반대편 미디어 1개 |
| 05 | `05_nup.svg` | content | 3-up 카드 |
| 06 | `06_stat.svg` | content | 전후 대비 수치 |
| 07 | `07_data.svg` | chart | 막대 차트 + 노란 카드 |
| 08 | `08_closing.svg` | closing | 마무리 — 노란 물결 |

---

## VIII. Reproduction Rules

1. 제목은 **x=96 좌측** 또는 **x=640 중앙** 둘 중 하나. 그 외 위치 금지.
2. 좌측 정렬 제목 아래에는 반드시 강조 밑줄. 중앙 정렬이면 제목 뒤 틴트 원.
3. 틴트 장식 2~5개, 최소 2개는 경계 밖으로.
4. 노란 면 위 글자는 `#404040`. 흰 글자 금지(1.38:1).
5. 본문 18pt 미만 금지 — 안 들어가면 글을 줄인다.
6. 노란 면이 화면의 2/3를 넘지 않는다.
7. 카드에 테두리선 대신 그림자.
8. 한 페이지 안에서 정렬(좌/중앙)을 섞지 않는다.
9. 사진 슬롯(03 미디어 띠 3칸, 04 원형)은 투명한 자리 표시 이미지 `../images/photo_slot.png`를 가리키고, 뒤의 줄무늬 판은 레이아웃 요소다. 적용할 때 프로젝트 `images/`의 실제 사진으로 바꾼다.

**금지 — 대신 할 것**

| 금지 | 대신 |
|---|---|
| 두 번째 강조색 | 틴트↔프라이머리 명도 단계 |
| `--primary`로 글자 (본문·라벨 불문) | `--ink` 글자 + 뒤에 틴트 원/노란 면 |
| 로고, 제각각인 머리글·바닥글 | 넣지 않는다. 보고용이면 §VI-b 크롬을 전 본문 화면에 동일 좌표로 |
| 장식 도형을 화면 안에 온전히 | 한쪽을 경계 밖으로 자른다 |
| 틴트 위에 본문 | 틴트는 글자 없는 영역에만 |
