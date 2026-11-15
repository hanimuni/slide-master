---
deck_id: red-pin-editorial
kind: deck
native_structure_mode: structured
category: government
summary: 흰 지면 · 빨강 한 곳 · 사진이 주인공인 편집형 — 대국민 정책 발표, 사업 소개, 사진이 있는 성과 보고
keywords: [policy, public, editorial, photography, pin, 대국민, 정책발표]
primary_color: "#E60023"
canvas_format: ppt169
canvas_width: 1280
canvas_height: 720
canvas_viewbox: "0 0 1280 720"
source_canvas_width: 960
source_canvas_height: 540
source_viewbox: "0 0 960 540"
replication_mode: standard
page_count: 8
theme_mode: mixed
placeholders:
  01_cover: ["{{KICKER}}", "{{TITLE_1}}", "{{TITLE_2}}", "{{LEAD}}", "{{ORG_DATE}}", "{{IMAGE_COVER}}"]
  02_statement: ["{{TITLE}}", "{{LEAD}}", "{{WORD}}", "{{TAG}}", "{{SOURCE}}"]
  03_toc: ["{{TITLE_1}}", "{{TITLE_2}}", "{{LEAD}}", "{{ITEM_1_HEAD}}", "{{ITEM_1_SUB}}", "{{IMAGE_PORTRAIT}}"]
  04_photo_mosaic: ["{{KICKER}}", "{{TITLE_1}}", "{{TITLE_2}}", "{{BODY_1}}", "{{BODY_2}}", "{{FIGURE}}", "{{FIGURE_LABEL}}", "{{IMAGE_MOSAIC_1}}", "{{IMAGE_MOSAIC_2}}", "{{IMAGE_MOSAIC_3}}", "{{IMAGE_MOSAIC_4}}", "{{IMAGE_MOSAIC_5}}"]
  05_cards: ["{{TITLE}}", "{{LEAD}}", "{{CARD_1_NO}}", "{{CARD_1_HEAD}}", "{{CARD_1_BODY}}", "{{CARD_1_CASE}}", "{{SOURCE}}"]
  06_stat_dark: ["{{FIGURE}}", "{{UNIT}}", "{{CAPTION}}", "{{CHIP_1}}", "{{CHIP_2}}", "{{X_1}}", "{{X_LAST}}", "{{SOURCE}}"]
  07_compare: ["{{TITLE}}", "{{LEAD}}", "{{P1_BEFORE}}", "{{P1_AFTER}}", "{{P1_LABEL}}", "{{P2_BEFORE}}", "{{P2_AFTER}}", "{{P2_LABEL}}", "{{SOURCE}}"]
  08_closing: ["{{WORD}}", "{{MESSAGE}}", "{{CONTACT_1}}", "{{CONTACT_2}}", "{{COUNTER_LABEL}}", "{{COUNTER_VALUE}}"]
chrome_placeholders: ["{{WORDMARK}}", "{{NAV_1}}", "{{NAV_2}}", "{{NAV_3}}", "{{NAV_4}}", "{{FOOTER}}", "{{PAGE}}"]
---

# Red Pin Editorial Deck — Design Specification

> 출처: `projects/20261114_그냥드림_pinterest_fx`에서 실제로 빌드해 검수를 마친 15화면 덱(27슬라이드).
> 그 덱은 **960×540pt**로 지었고, 이 스펙과 SVG 로스터는 저장소 표준인 **1280×720px** 기준이다.
> 변환 계수 **×4/3** (pt → px). 측정 원장은 같은 폴더의 [`design.md`](./design.md) / [`design.json`](./design.json).
> 색·타입·간격의 뿌리는 사용자가 지정한 `DESIGN-pinterest.md`이고, 이 문서는 그것을 **발표 화면 규격으로 환산한 적용본**이다.

---

## I. Template Overview

| Property | Description |
| --- | --- |
| **Template Name** | red-pin-editorial |
| **Display Name** | Red Pin Editorial Deck |
| **Use Cases** | 대국민 정책 발표, 공공사업 소개, 사진이 있는 성과 보고, 서비스 안내 |
| **Design Tone** | 사진이 말하고 크롬은 비킨다. 흰 지면 위에 빨강이 딱 한 곳 |
| **Theme Mode** | Mixed — 흰 지면이 기본, 수치·인용·안내 세 종류만 어두운 판 |

**Anti-mood**: "다색 인포그래픽", "카드마다 드롭섀도", "파스텔 그라데이션 배경", "강조색 두 개 이상".

**Litmus test**: 빨강을 전부 먹색으로 바꿔도 읽는 순서가 유지되는가. 유지되면 통과 — 위계는 **크기와 위치**가 만들고 빨강은 행동(클릭·지금 보는 부)만 가리킨다.

---

## II. Canvas Specification

| Property | Value |
| --- | --- |
| **Format** | Standard 16:9 (`ppt169`) |
| **Dimensions** | 1280 × 720 px |
| **viewBox** | `0 0 1280 720` |
| **좌우 여백** | 75px (56pt) |
| **본문 영역** | y 187 ~ 651px (140 ~ 488pt) |
| **그리드** | 8px 베이스(원본 웹 규칙) → 이 캔버스에서 **11px 그리드**, 카드 사이 간격 21px |
| **Footer chrome** | §VI 마스터 크롬이 **기본 ON**. 표지·마무리만 OFF |

---

## III. Color Scheme — LOCKED

| Role | HEX | Token | Purpose |
| --- | --- | --- | --- |
| Canvas | `#FFFFFF` | `--canvas` | 기본 지면 |
| Surface soft | `#FBFBF9` | `--surface-soft` | 아주 옅은 면 분리 |
| Card | `#F6F6F3` | `--card` | 카드·칩 바탕 |
| Secondary bg | `#E5E5E0` | `--secondary-bg` | 한 단계 짙은 면, 비활성 요소 |
| Hairline | `#DADAD3` | `--hairline` | 1px 구분선·푸터선 |
| Ink | `#000000` | `--ink` | 제목, 큰 숫자, 활성 칩 바탕 |
| Body | `#33332E` | `--body` | 본문 |
| Mute | `#62625B` | `--mute` | 푸터·캡션·비활성 칩 글자 |
| Ash | `#91918C` | `--ash` | 출처줄 |
| Surface dark | `#262622` | `--surface-dark` | 어두운 판(수치·인용·안내) |
| Accent | `#E60023` | `--accent` | **화면당 한 곳**: 워드마크, 현재 부 표시, 클릭 알약, 취소선, 지도 핀, 카드 번호 |

**금지**: 위 11개 외 HEX 금지. 두 번째 강조색 금지. 큰 숫자를 빨강으로 칠하지 않는다(숫자는 ink 또는 흰색).

> **상표 주의** — `#E60023`은 Pinterest의 브랜드 레드다. 사내·공공 배포본에서는 기관 색으로 바꾸고,
> 바꿀 때 대비만 지키면 나머지 규칙은 그대로 산다(Litmus test 참조).

### 대비

| 조합 | 대비비 | 판정 |
|---|---|---|
| `#000000` on `#FFFFFF` | 21.0 : 1 | AAA |
| `#33332E` on `#FFFFFF` | 13.6 : 1 | AAA |
| `#62625B` on `#F6F6F3` | 5.6 : 1 | AA |
| `#91918C` on `#FFFFFF` | 3.0 : 1 | 출처줄(13px 이상)에만 허용 |
| `#FFFFFF` on `#E60023` | 5.0 : 1 | AA |
| `#FFFFFF` on `#262622` | 16.1 : 1 | AAA |

---

## IV. Typography System

**Pretendard 한 패밀리.** 원본의 Pin Sans는 상용이고, 그 문서가 권한 대체가 Inter이며, Pretendard의 라틴이 Inter 계열이라
한글·영문·숫자를 한 벌로 끝낸다. 위계는 **굵기와 크기로만** 만든다.

| Slot | px (1280 기준) | pt | Weight | Tracking |
| --- | ---: | ---: | --- | --- |
| `cover_title` | 93 | 70 | SemiBold 600 | -1.2px |
| `statement` | 59~253 | 44~190 | SemiBold 600 | -1.2px |
| `page_title` | 37 | 28 | SemiBold 600 | -1.2px |
| `governing` | 29 | 22 | Regular 400 | 0 |
| `card_head` | 28 | 21 | SemiBold 600 | -0.5px |
| `subheading` | 24 | 18 | SemiBold 600 | 0 |
| **`body`** | **21** | **16** | Regular 400 | 0 |
| `body_sm` | 19 | 14 | Regular 400 | 0 |
| `caption` | 16 | 12 | Medium 500 | 0 |
| `source` | 13 | 10 | Regular 400 | 0 |

- 글꼴 스택: `"Pretendard SemiBold", Pretendard, "Malgun Gothic", sans-serif`
- PPTX로 내보낼 때 한글은 `Font.NameFarEast`까지 같은 이름으로 지정한다(안 하면 한글만 기본 서체로 떨어진다).
- 행간 1.4(본문) / 1.15(제목). 본문은 21px 미만으로 내리지 않는다.

---

## V. Page Roster

| # | File | Page Type | Chrome | 내용 슬롯 |
|---|---|---|---|---|
| 01 | `01_cover.svg` | 표지 | OFF | 머리말, 제목 2줄(둘째 줄 빨강), 한 줄 설명, 기관·날짜, 우측 사진 패널 |
| 02 | `02_statement.svg` | 한 낱말 선언 | ON | 큰 낱말 + 빨간 취소선 + 꼬리말 |
| 03 | `03_toc.svg` | 목차 | ON | 제목 2줄, 설명, 번호 항목 6개, 원형 사진 |
| 04 | `04_photo_mosaic.svg` | 사진 모자이크 + 본문 | ON | 불규칙 타일 5칸(사진 슬롯 5개 — **한 장을 나눠 담는다**), 빨간 수치 칸, 머리말·제목·본문 2줄 |
| 05 | `05_cards.svg` | 번호 카드 3장 | ON | 번호·제목·본문·구분선·사례 라벨 |
| 06 | `06_stat_dark.svg` | 대표 수치 | ON(어두운 판) | 큰 숫자, 단위, 설명, 보조 칩 2개 |
| 07 | `07_compare.svg` | 전후 비교 | ON | 전(stone)·후(red) 화살표 두 쌍, 값 4개, 지표 라벨 2개 |
| 08 | `08_closing.svg` | 마무리 | OFF | 큰 인사말, 한 줄 메시지, 연락처 두 줄 |

로스터 밖 장표가 필요하면 05(카드)나 04(사진+본문)를 변형한다. 새 페이지 종류를 추가할 때도 §VI 크롬 좌표와 §III·§IV는 고정이다.

---

## VI. Master Chrome — 전 페이지 동일 좌표

| 요소 | 좌표(px) | 규격 |
|---|---|---|
| 워드마크 | x 75, y 40 | 17px SemiBold, `--accent` |
| 내비 알약 | 우측 정렬, y 37, 높이 29, 사이 8 | 완전 둥근. 현재 부 = `--ink` 바탕 + 흰 글자, 나머지 = `--card` 바탕 + `--mute` 글자, 15px |
| 제목 | x 75, y 83 | `page_title` 37px |
| 거버닝 메시지 | x 75, y 136 | `governing` 29px, 명사형 종결 한 줄 |
| 본문 영역 | y 187 ~ 651 | — |
| 출처 | 우측 정렬, y 651 | `source` 13px, `--ash` |
| 푸터선 | x 75 ~ 1205, y 675 | 1px `--hairline` |
| 푸터 글 / 쪽번호 | y 685, 좌 / 우 | 14px `--mute` |

**SVG 계약** — 마스터 배경(`master-bg`)은 전 페이지가 흰색으로 동일하다. 06의 어두운 판은 마스터가 아니라 **레이아웃 아톰**(`dark-board`)으로 깔고, 칩·선·카드 같은 고정 요소는 모두 루트 레벨 아톰이며 슬롯보다 먼저 칠한다. 글자 슬롯은 `<g ...-slot>` 하나에 캐리어 `<text>` 하나, 사진 슬롯은 캐리어가 `<image>`다.

제목·거버닝 메시지는 **선택 슬롯**이다. 장면이 상단까지 그림을 채우는 페이지(06 같은 수치 판)는 제목을 비우고 장면 자체의 문구가 제목 역할을 한다. 비울 때도 워드마크·내비·푸터는 남긴다.

---

## VII. Signature Elements

1. **알약 내비** — 부(PART)를 칩으로 세우고 현재 부만 검정으로 반전. 이 덱의 서명 제스처다.
2. **빨강 한 곳** — 한 화면에 빨간 요소는 하나. 두 개가 되면 하나를 먹색으로 내린다.
3. **핀 카드** — 사진은 카드에 꽉 채우고 안쪽 여백 0. 라벨은 사진 아래가 아니라 **사진 위 흰 알약**으로 얹는다.
4. **번호 카드** — 번호(30px `--accent`) / 제목(28px ink) / 본문(20px body) / 구분선 / 사례 라벨(19px `--accent`). 카드 안쪽 여백 32px 고정, 아래 여백이 남으면 카드 높이를 줄인다.
5. **어두운 판** — `--surface-dark`. 대표 수치·인용·이용 안내 세 종류에만 쓰고, 한 덱에서 네 화면을 넘기지 않는다.

**금지 5**: 장식용 그라데이션 / 카드 드롭섀도(모달 한 겹만 예외) / 날카로운 모서리 버튼 / 16px과 32px 사이의 모서리 값 / 사진 위에 글자를 직접 얹기(가림막이나 알약 없이).

**모서리**: 16px(카드·칩 기본) · 32px(큰 사진 카드·모달) · 완전 둥근(알약). 그 사이 값은 쓰지 않는다.

---

## VIII. Image System

- 사진은 **세로 2:3 또는 4:5**를 기본으로 하고, 가로 사진은 표지·인용·마무리에만 쓴다.
- 모자이크(04)는 한 장을 불규칙한 칸으로 나눈 것이다. 여러 장을 섞지 않는다.
- 인물 사진은 정면·자연광·따뜻한 중성 톤. 기관 로고·간판 글자가 보이지 않게 한다.
- 생성 이미지를 쓰면 화면 한 곳에 'AI 생성 이미지'를 밝힌다.
- 템플릿에는 샘플 사진을 넣지 않는다. 적용할 때 프로젝트의 `images/`에서 가져오고 SVG는 `../images/<name>`로 참조한다.

---

## IX. Reproduction Notes

원본 덱은 PowerPoint COM으로 지었고 모핑·트리거 애니메이션이 들어 있다. **SVG 템플릿은 정지 화면의 아이덴티티와 구조만** 담는다.
움직임이 필요하면 `tools/`의 스크립트로 같은 규격을 PPTX에서 다시 만든다.

| 페이지 | 원본 화면 | 움직임이 필요할 때 쓰는 카탈로그 레시피 |
|---|---|---|
| 01 표지 | 화면 01 | 201 글자 구멍으로 열리는 표지 |
| 02 선언 | 화면 02 | 383 취소선이 그어지며 물드는 글자 |
| 03 목차 | 화면 03 | 394 둥근 사진과 번호 목차 |
| 04 모자이크 | 화면 04 | 208 위아래에서 모이는 사진 모자이크 |
| 05 카드 | 화면 05·11 | 335 번호 홈 사진 카드 / `tools/s11_models.ps1` |
| 06 수치 | 화면 08·09 | 112 큰 숫자 + 면적 그래프 / 128 한 장에 숫자 하나 |
| 07 비교 | 화면 10 | 378 선에서 자라는 화살표 두 쌍 |
| 08 마무리 | 화면 15 | 187 숫자가 오르며 차오르는 맺음말 |

그 밖에 쓴 레시피: 392(연도 타임라인) · 115(사진 위 인용) · 368(대한민국 지도 핀) · 188(세 폭 안내장).
레시피는 자기 색·서체를 하드코딩하므로 **합친 뒤 `tools/conform.ps1`로 이 스펙의 색·크기로 교정**해야 한다.
