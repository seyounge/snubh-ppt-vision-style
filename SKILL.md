---
name: snubh-ppt-vision-style
description: |
  Use this skill when the user asks to create a PPTX presentation in the official SNUBH Vision corporate template style — restricted to the Pretendard typeface only, locked to LAYOUT_WIDE (13.333" × 7.5"), built around the SNUBH Royal Blue + Deep Navy + Sky-spectrum palette, and laid out via the Canonical 8-Zone Content-Slide Anatomy (chapter top-left · wordmark top-right · headline · subtitle · body diagram · Implication (시사점) message · source bottom-left · page number bottom-right). Triggers include: "#snubh-vision", "#snubh ppt vision", "비전 PPT", "SNUBH 비전 템플릿", "공식 SNUBH 발표자료", "vision style ppt", "SNUBH 공식 템플릿". Generates decks that read like the official SNUBH_VisionPPT(16.9) corporate template: photo-hero or solid-navy cover with 60pt Pretendard hero, sky-blue eyebrow accents, 20pt Royal Blue (#0047BA) section heads on white canvas, hard-cornered palette swatches, and a data-table aesthetic with blue header rows.
license: Internal SNUBH use
---

## ⚠ MANDATORY LOGO OVERRIDE — supersedes any wordmark instructions below

The top-right corner of EVERY slide MUST display the official SNUBH dual-wordmark logo
as an **IMAGE FILE** — never as text, rich-text array, or `addText()` calls.

- **Light-canvas asset:** `assets/snubh-logo-wordmark.png` — dark-navy wordmark on transparent (source artwork).
- **Dark / saturated-canvas asset:** `assets/snubh-logo-wordmark-dark.png` — 음영-반전 variant. Navy strokes & wordmark text are converted to **white**; the white SNU lettermark inside the shield is converted to **transparent** so the navy slide background shows through as the lettermark cutout. The result on a navy canvas: white wordmark + solid white shield silhouette + navy SNU lettermark visible inside.
- **Position (10" × 5.625" slide):** `x: 7.85, y: 0.22, w: 1.95, h: 0.45` (right-anchored, top margin 0.22").
- **Position (LAYOUT_WIDE 13.333" × 7.5" — e.g. snubh-ppt-vision-style):** `x: 10.40, y: 0.30, w: 2.40, h: 0.28`.
- **Method:** pick the variant by canvas, then `slide.addImage({ path, x, y, w, h })`. **No backing plate, no glow, no text fallback.**

### Canvas-aware variant dispatch

| Canvas | Variant | Notes |
|---|---|---|
| **Light** (white, surface, pastel tints) | `snubh-logo-wordmark.png` | Dark-navy wordmark renders directly on the light surface. |
| **Dark** (navy `1F2937`, brand-navy `001F63`, near-black `131313`) | `snubh-logo-wordmark-dark.png` | Shade-inverted variant. White wordmark + navy lettermark cutout against the navy slide bg. |
| **Saturated color block** (acid-mint, ultraviolet, yellow, brand-purple, etc.) | `snubh-logo-wordmark-dark.png` | The shade-inverted variant reads on any non-light canvas. The earlier white-plate rule is OBSOLETE — do NOT add a backing plate. |

### Reference implementation (pptxgenjs)

```javascript
const path = require("path");
const SKILL_DIR = __dirname; // resolves to this skill's directory at runtime
const LOGO_LIGHT = path.join(SKILL_DIR, "assets", "snubh-logo-wordmark.png");
const LOGO_DARK  = path.join(SKILL_DIR, "assets", "snubh-logo-wordmark-dark.png");

function addWordmark(slide, canvas /* "light" | "dark" | "color-block" */) {
  const src = canvas === "light" ? LOGO_LIGHT : LOGO_DARK;
  slide.addImage({ path: src, x: 7.85, y: 0.22, w: 1.95, h: 0.45 });
}
```

### Reference implementation (python-pptx)

```python
from pathlib import Path
from pptx.util import Inches

SKILL_DIR  = Path(__file__).parent
LOGO_LIGHT = SKILL_DIR / "assets" / "snubh-logo-wordmark.png"
LOGO_DARK  = SKILL_DIR / "assets" / "snubh-logo-wordmark-dark.png"

def add_wordmark(slide, canvas="light"):  # "light" | "dark" | "color-block"
    src = LOGO_LIGHT if canvas == "light" else LOGO_DARK
    slide.shapes.add_picture(str(src), Inches(7.85), Inches(0.22),
                             Inches(1.95), Inches(0.45))
```

### What this OVERRIDES

This block supersedes any earlier instruction in this `SKILL.md` that says to:
- render the wordmark via `addText` rich-text arrays (`SNUBH ` + `분당서울대학교병원`)
- size `SNUBH` at 11pt and `분당서울대학교병원` at 10pt
- color the wordmark with brand-purple, navy, mint, ultraviolet, or any text color token
- separate the English mark and Korean clarifier into two text runs
- omit the logo on certain canvas types
- place a **white rounded-rectangle plate behind the logo** on dark or saturated canvases — this earlier rule is REPLACED by the shade-inverted dark variant
- apply an **outer glow / drop shadow** to the light logo as a workaround on dark canvases — also REPLACED by the shade-inverted dark variant

**The two image assets (`assets/snubh-logo-wordmark.png` for light canvases, `assets/snubh-logo-wordmark-dark.png` for dark or saturated canvases) are the single source of truth.** The wordmark is NEVER omitted from any slide and is NEVER reproduced as text.

---

# SNUBH PPT — Vision Template (Pretendard-Only) Design System

## Overview

This skill produces PowerPoint decks that read like the **official SNUBH Vision corporate template** (`SNUBH_VisionPPT(16.9).pptx`): a confident corporate-vision brand voice anchored on Royal Blue and Deep Navy, with a sky-blue accent spectrum that does the lighter visual work. Each deck typically opens with a full-bleed photographic cover carrying a 33pt sky-light eyebrow over a 60pt white hero, then steps through alternating content surfaces: white-canvas content slides with 20pt Royal Blue section heads, two-column vision-statement slides, palette-swatch references, and data tables built around a Royal Blue header row.

The system has three distinct surface modes that compose down the deck:

1. **Full-bleed photo cover or solid Deep Navy hero** (`001F63`) — for the title slide, chapter divider, and closing slide. The eyebrow is rendered in **Sky-Light** (`8ABCE7`) at 33pt UPPERCASE, the hero in 60pt Pretendard Bold white, and a thin sky-blue rule sits above the date/byline footer block. Photo covers are scarce — at most one per deck.
2. **White canvas** (`FFFFFF`) — the dominant content surface. Hosts numbered section content, two-column vision statements, comparison tables, and palette references.
3. **Royal Blue chrome** (`0047BA`) — the dominant accent that carries section headlines (20pt SemiBold), table header rows, KPI numbers, the dual SNUBH wordmark on light backgrounds, and 8pt-rectangle CTAs.

The signature typographic moves are: **Pretendard Bold (weight 700)** for the cover hero only (60pt — the single place this skill reaches for full Bold), **Pretendard SemiBold (weight 600)** for every other headline tier (44pt → 14pt) with negative tracking on display sizes, **Pretendard Medium (weight 500)** for date/byline and button labels, and **Pretendard Regular (weight 400)** at `lineSpacingMultiple: 1.40` for body. Body leading is tighter than the documentation-flavored Notion sibling skill (1.55) — this is a corporate-vision deck, not a documentation surface.

**Most importantly — buttons and table headers are 8pt-rounded RECTANGLES, palette swatches and hero bands are HARD-CORNERED, and only status badges or pill tabs use full-pill radius.** The Vision template's geometry is sharp-corporate: hero bands and color swatches stay flat (radius 0), chrome (buttons, inputs, eyebrow strips) sits at 8pt, content cards at 12pt, large feature panels at 16pt.

**Key Characteristics:**
- Photo or Deep Navy (`001F63`) full-bleed cover with 33pt Sky-Light UPPERCASE eyebrow + 60pt Pretendard Bold white hero
- Royal Blue (`0047BA`) as the dominant accent across section heads, tables, CTAs, and the SNUBH wordmark
- Sky-spectrum (`48A1E1` Mid · `8ABCE7` Light · `C8E0F4` Pale · `E6F1FA` Ice) for accents, charts, and tinted card surfaces
- Hard-cornered palette swatches (`rectRadius: 0`) — the official Vision palette is shown as flat color blocks, not rounded chips
- 8pt rectangle buttons and 12pt cards — never pills outside of status badges
- 13.333" × 7.5" `LAYOUT_WIDE` aspect (1920 × 1080 px) — never `LAYOUT_16x9` (10 × 5.625")
- Dual SNUBH wordmark (`SNUBH 분당서울대학교병원`) in Royal Blue or White, top-right, on every slide
- One photo-cover maximum per deck — additional "this is a moment" slides use solid `001F63` navy
- Body leading tightened to `1.40` (corporate-vision register, not documentation register)
- Numbered section heads (`3. 소제목 자리입니다`) in 20pt Royal Blue SemiBold — the template's signature content-head pattern

## MANDATORY GLOBAL RULES — APPLY TO EVERY SLIDE

### Rule 1 — Pretendard is the ONLY typeface

- All text on every slide MUST use `Pretendard`, `Pretendard SemiBold`, or `Pretendard Medium` as `fontFace`. No other family — never Inter, Noto Sans KR, Roboto, Calibri, Arial, Helvetica, or system-ui.
- Available weights: Thin (100), ExtraLight (200), Light (300), Regular (400), **Medium (500)**, **SemiBold (600)**, **Bold (700)**, ExtraBold (800), Black (900).
- For the **cover hero (60pt MAIN TITLE only)**: use `fontFace: "Pretendard"` with `bold: true` — this is the sole place in the system that calls for full Bold/700, mirroring the official template's `<a:rPr sz="6000" b="1">` markup.
- For **all other headlines** (≥ 14pt): use `fontFace: "Pretendard SemiBold"` (NOT `bold: true` on regular Pretendard). SemiBold is the brand voice for content headlines.
- For **date / byline / button labels / page numbers**: use `fontFace: "Pretendard Medium"` at the size specified in the typography ladder.
- For **body**: use `fontFace: "Pretendard"` (Regular) with `lineSpacingMultiple: 1.40` — tighter than the Notion sibling's 1.55 because this is a vision deck, not a documentation surface.

```javascript
// ✅ CORRECT — cover hero (the ONLY place Bold/700 is used)
slide.addText("AI Native 병원,\n지금이 변곡점.", {
  fontFace: "Pretendard", bold: true, fontSize: 60,
  charSpacing: -1, lineSpacingMultiple: 1.10,
  color: "FFFFFF",
});

// ✅ CORRECT — content section head (SemiBold, NOT bold)
slide.addText("3. 추진 전략", {
  fontFace: "Pretendard SemiBold", fontSize: 20,
  color: "0047BA",
});

// ❌ WRONG — bold: true on a content head renders weight 700, breaking the SemiBold register
slide.addText("3. 추진 전략", {
  fontFace: "Pretendard", bold: true, fontSize: 20,
  color: "0047BA",
});
```

### Rule 2 — SNUBH dual wordmark on EVERY slide (top-right)

- Every slide MUST carry the dual wordmark in the top-right corner: **`SNUBH`** (English brand mark) + **`분당서울대학교병원`** (Korean full name) rendered inline as a single rich-text run.
- Position on `LAYOUT_WIDE`: `x: 9.40, y: 0.30, w: 3.50, h: 0.32`. Right-aligned. Never moves.
- Style on **white canvas**: `SNUBH` → 11pt SemiBold, `0047BA` (Royal Blue). `분당서울대학교병원` → 10pt SemiBold, `0047BA`, `charSpacing: -1`.
- Style on **Deep Navy hero** (`001F63`) or photo cover: same sizing, both runs in `FFFFFF`.
- Implementation: a single `addText` call with a rich-text array of two run objects — NEVER two separate `addText` calls. Splitting into two calls breaks vertical alignment and is a defect.

```javascript
function addWordmark(slide, surface /* "light" | "dark" */) {
  const c = surface === "light" ? "0047BA" : "FFFFFF";
  slide.addText([
    { text: "SNUBH ", options: { fontFace: "Pretendard SemiBold", fontSize: 11, charSpacing: 0, color: c } },
    { text: "분당서울대학교병원", options: { fontFace: "Pretendard SemiBold", fontSize: 10, charSpacing: -1, color: c } },
  ], {
    x: 9.40, y: 0.30, w: 3.50, h: 0.32,
    align: "right", valign: "middle", margin: 0,
  });
}
```

### Rule 3 — Slide aspect is `LAYOUT_WIDE` (13.333 × 7.5"), NEVER `LAYOUT_16x9` (10 × 5.625")

The official Vision template ships at EMU `cx=12192000 cy=6858000` = exactly 13.333" × 7.5". Every pptxgenjs presentation produced by this skill MUST set `pres.layout = "LAYOUT_WIDE"`. Producing a 10 × 5.625" deck is a defect — coordinates documented in this skill assume the wide canvas, and shrinking the canvas breaks the vertical rhythm tables, the wordmark anchor, and the cover hero proportions.

```javascript
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 × 7.5 in — required
```

### Rule 4 — Royal Blue (`0047BA`) and Deep Navy (`001F63`) are the dominant pair; sky tints are accents only

The two anchor colors are Royal Blue (`0047BA` — section heads, table headers, primary CTA, wordmark on light canvas) and Deep Navy (`001F63` — hero band, chapter divider, closing surface). They are **paired**, never substituted. The sky spectrum (`48A1E1`, `8ABCE7`, `C8E0F4`, `E6F1FA`) is **accent-only** — never use a sky tint as a primary CTA fill or as a hero band. The pale tints (`C8E0F4`, `E6F1FA`) are reserved for tinted table rows and soft card surfaces.

This is the single rule that distinguishes this skill from the sibling `snubh-ppt-notion-style` (which uses Notion Purple `6940B7` as the primary CTA). NEVER mix Notion purple into a Vision-style deck.

### Rule 5 — One photo-hero cover per deck (maximum)

The full-bleed photographic cover is the deck's most expensive visual moment and is reserved for the title slide. Chapter dividers and closing slides MAY use solid `001F63` navy (the `title-cover-navy` variant), but they MUST NOT introduce a second photo background. Two photo covers in one deck dilutes the cover's authority and breaks the official Vision template's "one moment" discipline.

If the deck genuinely needs a second photographic surface (e.g., a section opener that shows a clinical scene), use a contained image card on a white canvas — never another full-bleed photo.

### Rule 6 — Korean display headlines ≥ 40pt require explicit `lineSpacingMultiple` and capped tracking

Korean Hangul has different optical density than Latin script. Without explicit handling, two failures appear:

**Problem 1 — Excessive line gap.** PowerPoint's default Korean line height (~1.4–1.5×) leaves too much vertical space between lines on display copy, breaking the editorial-tight cover hero look.

**Problem 2 — Over-tight character spacing.** Negative tracking that works for Latin (`-2`) causes Korean jamo to visually separate. Cap Korean `charSpacing` at `-1`.

**Mandatory rules for Korean display headlines (any text ≥ 20pt with Korean):**

1. Always set `lineSpacingMultiple` explicitly per the typography ladder. For multi-line Korean covers, target `1.05–1.10`.
2. Cap `charSpacing` at `-1` for Korean-dominant strings. Use `-2` only for Latin-only display copy.
3. Size cap for multi-line Korean titles: **60pt on cover** (single or double line), **40pt on content slides** (multi-line).
4. Use `fontFace: "Pretendard SemiBold"` for clean weight rendering on Korean glyphs (cover Bold/700 is the documented exception).

```javascript
// ✅ CORRECT — Korean cover hero, 2 lines
slide.addText("AI Native 병원,\n지금이 변곡점.", {
  x: 0.60, y: 1.34, w: 9.00, h: 1.55,
  fontFace: "Pretendard", bold: true, fontSize: 60,
  charSpacing: -1, lineSpacingMultiple: 1.10,
  color: "FFFFFF", align: "left", valign: "top", margin: 0,
});
```

### Rule 7 — Korean body copy uses 개조식 (telegraphic / nominal-ending) style, NOT full sentences

Korean corporate / government / hospital decks follow the **개조식(箇條式)** convention — body copy is rendered as terse key-phrase fragments that end in a **noun, a nominalized verb (`-함`, `-됨`, `-임`, `-ㅁ`)**, or a bare modifier — **never as a full polite sentence ending in `-입니다 / -합니다 / -이다 / -한다 / -된다 / -다`**. Full sentences belong in the cover hero (Zone 3 headline) and the implication band (Zone 6 takeaway), where the deck is making a single declarative claim. **Everywhere else — Zone 4 subtitle is the only soft exception, and Zone 5 body bullets / table cells / card body / KPI captions / process stages / source line — Korean text MUST be 개조식.**

This is not a style preference; it is a **register requirement** for any deck that will sit on a Korean executive's desk (병원장·정보화실장·NIPA 심사위원·정부 R&D 사업단). A deck whose body bullets read like Twitter posts or chat messages reads as juvenile and breaks the Vision corporate register instantly.

**개조식 transformation rules (apply to all Korean body text on content slides):**

1. **Strip the polite verb ending.** `~합니다 / ~됩니다 / ~입니다 / ~이다 / ~한다 / ~된다` → drop the ending entirely or convert to nominal form `~함 / ~됨 / ~임`.
   - ❌ `데이터를 통합 관리합니다.`  →  ✅ `데이터 통합 관리`
   - ❌ `MLOps가 내재화됩니다.`        →  ✅ `MLOps 내재화` (or `MLOps 내재화됨`)
   - ❌ `환자 동선을 자동화한다.`      →  ✅ `환자 동선 자동화`

2. **Drop redundant subject markers (`은/는/이/가`) and object markers (`을/를`) where the meaning survives.** Korean 개조식 prefers compressed noun chains over full grammatical sentences.
   - ❌ `AI 거버넌스를 내재화하여 운영한다`  →  ✅ `AI 거버넌스 내재화 운영`
   - ❌ `데이터 사일로가 발생한다`           →  ✅ `데이터 사일로 발생`

3. **End every bullet, table cell, card item, and KPI label with a noun, nominalized verb, or modifier — never with `다 / 요`.** A trailing period is optional (most Korean 개조식 decks omit it on body fragments; keep it only on the implication band's full sentence in Zone 6).

4. **Keep parallel grammatical form across sibling bullets.** If the first bullet ends in a noun, all sibling bullets end in nouns. If the first bullet ends in `-함`, all siblings end in `-함`. Mixing nominal endings inside one card is a defect.

5. **Zones that REQUIRE 개조식 (Korean body):** Zone 5 body bullets · table cells · card body · KPI captions · process flow stage labels · 2-column compare card body · diagram annotations · source line (Zone 7) when written in Korean.

6. **Per-zone Korean-language register (the canonical split):**
   - **Zone 3 headline (중심문장)** — **개조식.** The slide's claim is rendered as a compressed key-phrase fragment ending in a noun, a nominalized verb (`-함 / -됨 / -임`), or a bare modifier — NEVER as a full sentence. A `-다` ending here reads as a textbook line; a `-합니다` ending reads as a chat message. Both break the corporate register. Cap at ~30 Korean characters (single line) or ~40 characters (two lines).
     - ❌ `단일 AI 도입으로는 병원이 AX-ready가 되지 않는다` (plain `-다` — textbook register)
     - ❌ `단일 AI 도입으로는 병원이 AX-ready가 되지 않습니다` (`-합니다` — too soft for a headline)
     - ✅ `단일 AI 도입만으로는 병원 AX-ready 불가`
     - ✅ `AICON 6대 운영체계 — RFP 요구사항 전(全) 커버`
   - **Zone 4 subtitle (설명문장)** — **REQUIRED to be a full Korean sentence in `합니다`체 (polite-formal speech), ending in `-합니다 / -됩니다 / -입니다`.** This is the **single zone in the deck where a full sentence appears**. The subtitle is the deck's spoken voice — it explains the headline to the reader as if the presenter were speaking respectfully to a hospital executive or a government review panel. Never end Zone 4 with `-다` (plain declarative — too curt for the spoken register), never with a noun (would collapse it into 개조식 like every other zone), and never with `-요` (too casual for corporate decks).
     - ❌ `솔루션 단위 도입은 화면·계정·데이터 사일로를 만들 뿐 — RFP가 요구하는 ‘통합 의료서비스 모델’이 되지 못한다` (plain `-다` form — too curt for spoken voice)
     - ❌ `솔루션 단위 도입은 사일로 양산 — 통합 의료서비스 모델 미달` (개조식 — collapses into headline/body register)
     - ✅ `솔루션 단위 도입은 화면·계정·데이터 사일로를 만들 뿐이며, RFP가 요구하는 ‘통합 의료서비스 모델’이 되지 못합니다`
     - ✅ `데이터·모델·플랫폼·거버넌스·임상워크플로·운영지원 6개 축으로 RFP 13개 요구사항을 빠짐없이 커버합니다`
   - **Zone 5 body (본문 / bullets · table cells · cards · KPI captions)** — **개조식.** Per the rules in 1–5 above. Sibling fragments share a parallel grammatical ending.
   - **Zone 6 implication band (시사점)** — **개조식.** The takeaway is rendered as a compressed key-phrase verdict ending in a noun or nominalized verb — NEVER as a full sentence. The Sky-Ice band + bold + `▶` glyph already carries the visual weight; a 개조식 verdict reads as final and authoritative, while a `-다` sentence reads as wordy and a `-합니다` sentence reads as soft. Cap at ~40 Korean characters.
     - ❌ `AICON은 단일 AI 솔루션이 아니라, RFP가 요구하는 ‘통합 의료서비스 모델’의 운영 기반이다.` (full `-다` sentence — too wordy for the band)
     - ❌ `AICON은 운영 기반입니다.` (`-합니다` — softens the verdict)
     - ✅ `AICON = 단일 AI 솔루션이 아닌, ‘통합 의료서비스 모델’의 운영 기반`
     - ✅ `6대 축 = 분리된 모듈이 아닌, 단일 운영 기반 위 통합 구조`

7. **Latin / English body copy is exempt from this rule** — English bullets, headlines, and implications follow English conventions (terse fragments, sentence case, no trailing period unless the bullet is itself a full sentence). The 개조식 rule applies only to Korean-language text. Likewise, the 합니다체 requirement on Zone 4 applies only when the subtitle is written in Korean; an English subtitle follows standard English sentence-case conventions.

```javascript
// ❌ WRONG — body bullets written as full polite sentences (chat-message register)
s.addText([
  { text: "• 화면·계정·데이터가 사일로화됩니다.\n", options: {} },
  { text: "• 솔루션마다 별도로 운영비가 들어갑니다.\n", options: {} },
  { text: "• AI 통합 거버넌스가 부재합니다.\n", options: {} },
  { text: "• 환자 동선과 임상 워크플로가 단절됩니다.", options: {} },
], {/* … */});

// ✅ CORRECT — 개조식, parallel noun-ending fragments
s.addText([
  { text: "• 화면·계정·데이터 사일로\n", options: {} },
  { text: "• 솔루션마다 별도 운영비·라이선스\n", options: {} },
  { text: "• AI 통합 거버넌스 부재\n", options: {} },
  { text: "• 환자 동선·임상 워크플로 단절", options: {} },
], {/* … */});

// ✅ ALSO CORRECT — 개조식 with `-함` nominal ending (when an action is being asserted)
s.addText([
  { text: "• 데이터 통합 관리됨\n", options: {} },
  { text: "• AI 거버넌스 내재화함\n", options: {} },
  { text: "• 환자 동선 전 구간 자동화함", options: {} },
], {/* … */});
```

**Common 개조식 transformations (memorize these patterns):**

| Full-sentence Korean (❌) | 개조식 (✅) |
|---|---|
| `데이터를 통합 관리합니다` | `데이터 통합 관리` |
| `사일로가 발생한다` | `사일로 발생` |
| `MLOps를 내재화한다` | `MLOps 내재화` |
| `워크플로가 자동화된다` | `워크플로 자동화` (or `자동화됨`) |
| `RFP 요구사항을 빠짐없이 커버한다` | `RFP 요구사항 전(全) 커버` |
| `안전성을 평가하는 워크플로` | `안전성 평가 워크플로` |
| `현장에서 즉시 적용 가능합니다` | `현장 즉시 적용` (or `현장 즉시 적용 가능`) |
| `다중 AI 모델을 카탈로그로 관리합니다` | `다중 AI 모델 카탈로그·버전 관리` |

**The two-tier register inside one slide (개조식 default + 합니다체 subtitle):**

```
Zone 3 — Headline / 중심문장 (개조식, ends in noun):
  "단일 AI 도입만으로는 병원 AX-ready 불가"

Zone 4 — Subtitle / 설명문장 (full sentence, 합니다체 — spoken voice):
  "솔루션 단위 도입은 화면·계정·데이터 사일로를 만들 뿐이며,
   RFP가 요구하는 ‘통합 의료서비스 모델’이 되지 못합니다"

Zone 5 — Body bullets (개조식, ends in nouns):
  • 화면·계정·데이터 사일로
  • 솔루션마다 별도 운영비·라이선스
  • AI 통합 거버넌스 부재
  • 환자 동선·임상 워크플로 단절

Zone 6 — Implication (개조식, ends in noun):
  "AICON = 단일 AI 솔루션이 아닌, ‘통합 의료서비스 모델’의 운영 기반"
```

This two-tier register — 개조식 noun-ending fragments for the slide's *claim* (Zone 3 headline), *evidence* (Zone 5 body), and *verdict* (Zone 6 시사점), with a single full polite-formal `-합니다` sentence for the deck's *spoken explanation* (Zone 4 subtitle) — is the canonical Korean corporate-deck rhythm. **Zone 4 is the ONLY full-sentence zone in the entire deck.** Never invert it. A headline / body / 시사점 written as a full sentence signals an immature deck; a subtitle written as 개조식 fragments collapses the spoken voice and makes Zone 4 indistinguishable from the surrounding fragments.

## Canonical 8-Zone Slide Anatomy (PRIMARY CONTENT TEMPLATE)

This is the **default content-slide layout** of the SNUBH Vision skill. Any slide that is NOT a cover (`title-cover-photo` / `title-cover-navy`), section divider (`section-opener-blue-band`), palette reference (`palette-swatches`), or closing (`closing-navy-thanks`) MUST follow this anatomy. The anatomy fixes eight distinct zones at exact coordinates so the reader's eye flows top-left → top-center → middle → bottom-center → corners in the same rhythm on every slide. Codified from the official SNUBH_VisionPPT(16.9) template's content-slide pattern (e.g., the AICON deck slide-2 archetype: `01 · 배경` → `단일 AI 도입으로는…` → `솔루션 단위 도입은…` → 도식 → `시사점: AICON은 단일 AI 솔루션이 아니라…`).

### Reading order (mandatory eye-flow)

1. Reader sees the **chapter / TOC** at the top-LEFT first (Zone 1) — orients to "where am I in the deck?"
2. Eye jumps to the top-RIGHT to confirm brand (Zone 2 — SNUBH wordmark, fixed by Rule 2)
3. Drops to the **headline (중심문장)** below the chapter — the slide's claim as a single 개조식 key phrase (Zone 3)
4. Reads the **subtitle (설명문장)** that explains how to interpret the headline (Zone 4)
5. Scans the **body diagram (설명 도식)** — the actual evidence (Zone 5)
6. Lands on the **Implication message (시사점)** at the bottom — the takeaway in bold (Zone 6)
7. Confirms credibility via the **source line (출처)** at bottom-LEFT (Zone 7)
8. Confirms position via the **page number** at bottom-RIGHT (Zone 8)

**This eye-flow is the system. Breaking the order, omitting a zone, or shuffling positions breaks the Vision corporate register.**

### The 8 zones (anchored to LAYOUT_WIDE 13.333" × 7.5")

| # | Zone | Korean | Position (x, y, w, h in inches) | Typography | Example |
|---|---|---|---|---|---|
| 1 | **Chapter / TOC** | 목차 | `x: 0.38, y: 0.33, w: 8.00, h: 0.30` (top-LEFT) | Pretendard SemiBold 12pt, charSpacing 1, color `vision-blue` | `"01 · 배경"` |
| 2 | **SNUBH wordmark** | 분당서울대 로고 | `x: 9.40, y: 0.30, w: 3.50, h: 0.32` (top-RIGHT) | See Rule 2 — dual rich-text run, Pretendard SemiBold 11/10pt, `vision-blue` on light / `on-dark` on navy | `SNUBH 분당서울대학교병원` |
| 3 | **Headline (중심문장)** | 중심문장 | `x: 0.38, y: 1.10, w: 12.50, h: 0.85` (center-TOP, full-width) | Pretendard SemiBold 24–28pt, charSpacing -1, lineSpacingMultiple 1.20, color `ink`; **Korean text MUST be 개조식 (noun-ending key phrase) — see Rule 7** | `"단일 AI 도입만으로는 병원 AX-ready 불가"` |
| 4 | **Subtitle (설명문장)** | 설명문장 | `x: 0.38, y: 1.49, w: 12.50, h: 0.50` (below Zone 3 — raised cumulative 40pt vs. legacy 2.05; the 2026-05-08 lift sequence is 2.05 → 1.91 → 1.77 → 1.63 → 1.49, each step −10pt to compress the headline-to-subtitle whitespace and pull table content higher into the body window) | Pretendard 13–14pt, lineSpacingMultiple 1.40, color `slate` (`#4B5563`); **Korean text MUST be a full sentence in `합니다`체 ending in `-합니다 / -됩니다 / -입니다` — see Rule 7** | `"솔루션 단위 도입은 화면·계정·데이터 사일로를 만들 뿐이며, RFP가 요구하는 ‘통합 의료서비스 모델’이 되지 못합니다"` |
| 5 | **Body diagram (설명 도식)** | 설명 도식 | `x: 0.38, y: 2.09, w: 12.50, h: 3.55` (center, the evidence area — raised cumulative 40pt vs. legacy 2.65; tracks the Zone 4 lift so the subtitle-to-body offset stays at exactly 0.60") | Mixed — chart, table, two-column compare, KPI strip, diagram, image | (any visual that fits inside the 12.50 × 3.55" body box) |
| 6 | **Implication message (시사점)** | 시사점 | `x: 0.38, y: 6.46, w: 12.50, h: 0.45` (bottom-CENTER band — lowered 0.16" / ≈0.4 cm vs. legacy 6.30 to give the body diagram more breathing room, applied 2026-05-10) | Sky-Ice (`#E6F1FA`) background fill + `"▶"` glyph (the diagrammatic implication marker — replaces the prior "시사점" / "So What" text label) in Pretendard SemiBold 14pt `vision-blue` + bold message in Pretendard SemiBold 12pt `ink`; **Korean text MUST be 개조식 (noun-ending key phrase) — see Rule 7** | `"AICON = 단일 AI 솔루션이 아닌, ‘통합 의료서비스 모델’의 운영 기반"` |
| 7 | **Source line (출처)** | 출처 | `x: 0.38, y: 7.05, w: 11.00, h: 0.30` (bottom-LEFT, **vertically aligned with the page number**) | Pretendard 9pt italic, color `steel` (`#6B7280`) | `"출처: NIPA 공모안내서 p.7 / AICON_AX-Ready 과제계획서 v2 §3"` |
| 8 | **Page number** | 페이지 숫자 | `x: 11.80, y: 7.05, w: 1.20, h: 0.30` (bottom-RIGHT) | Pretendard Medium 9pt, color `vision-blue` (or `on-dark` on navy), format `"NN / NN"` zero-padded two-digit | `"02 / 21"` |

### Vertical band map

```
y: 0.00  ┌────────────────────────────────────────────────────────────────┐
         │                                                                │
y: 0.30  │  [Zone 1: 목차 chapter]              [Zone 2: SNUBH wordmark]  │  ← top strip
y: 0.55  │  ──────────────────  vision-blue 0.04" accent rule  ─────────  │
         │                                                                │
y: 1.10  │  [Zone 3: 중심문장 headline                                ]   │  ← title block
         │                                                                │
y: 1.49  │  [Zone 4: 설명문장 subtitle                                ]   │
         │                                                                │
y: 2.09  │  ┌────────────────────────────────────────────────────────┐   │
         │  │                                                        │   │
         │  │       [Zone 5: 설명 도식 body diagram]                 │   │  ← body box
         │  │       (chart · table · 2-col · KPI · diagram)          │   │     (3.55" tall)
         │  │                                                        │   │
y: 5.64  │  └────────────────────────────────────────────────────────┘   │
y: 6.46  │  [Zone 6: 시사점 message — Sky-Ice band, full-width       ]   │  ← takeaway
y: 6.91  │                                                                │
y: 7.05  │  [Zone 7: 출처 source line]              [Zone 8: 02 / 21]    │  ← bottom strip (Z7 + Z8 share y)
y: 7.50  └────────────────────────────────────────────────────────────────┘
```

### Mandatory rules for the anatomy

1. **Zone 1 (Chapter / TOC) is required on every content slide.** Format `"NN · {Section Name}"` with a literal middle dot (`·`) and space. The `NN` is the chapter number (zero-padded two-digit). Section name in Korean or English. Color `vision-blue`.
2. **The Royal Blue accent rule at `y: 0.55`** (`x: 0.38, w: 8.66, h: 0.04, fill: vision-blue`) is the visual divider between Zone 1 and Zone 3. Always include — it locks the chapter strip visually.
3. **Zone 3 (Headline / 중심문장) carries one claim** — rendered in Korean as a 개조식 key-phrase fragment ending in a noun (per Rule 7), or in English as a terse sentence-case phrase. No semicolons, no bullet lists, no multi-clause stacks, no `-합니다` / `-다` polite or plain-declarative endings on Korean text. If the slide needs to make two claims, split into two slides. Cap length at ~30 Korean characters (single line) or ~40 characters (two lines), or ~70 Latin characters.
4. **Zone 4 (Subtitle / 설명문장) carries one explanatory line.** Always reads as a clarifier of Zone 3 — "why is the headline true?" or "how should I interpret it?" Cap at ~80 Korean characters.
5. **Zone 5 (Body diagram) MUST live entirely inside `y: 2.09` → `y: 5.64`** — that is **3.55" of vertical space**. NEVER let body content drift below `y: 5.68` (would collide with Zone 6 at `y: 6.46`) or above `y: 2.04` (would collide with Zone 4). If the body content cannot fit inside this window, simplify or split the slide. Don't shrink fonts below 9pt to fake fit. **Note (2026-05-08 fourth revision):** Zones 4 and 5 have now been lifted four times in succession on the same day, each lift −10pt (≈0.14"), taking the cumulative shift to 40pt (≈0.56") from the original legacy coordinates. The lift sequence is: subtitle 2.05 → 1.91 → 1.77 → 1.63 → 1.49; body 2.65 → 2.51 → 2.37 → 2.23 → 2.09; body bottom 6.20 → 6.06 → 5.92 → 5.78 → 5.64. The driver across all four iterations was a table-heavy content slide ("6대 운영체계 세부 실증") where (a) the optical air pocket between the headline (`y: 1.10`, `h: 0.85`, ending at 1.95) and the legacy subtitle felt distractingly empty, and (b) tables with an integrated `시사점` final row visually merged with the Sky-Ice band above. The new clearance from body bottom (`5.64`) to the 시사점 band (`6.30`) is **0.66"** — generous enough that even 7-row tables with comfortable bottom-margin breathing room sit decisively separated from the takeaway band, and the headline-to-subtitle gap is now a tight 0.39" (`headline ends at 1.95 − 0.46" overlap of subtitle ascender region` collapses to zero perceived air).
6. **Zone 6 (Implication / 시사점 message) is REQUIRED on every content slide following this anatomy.** It is not optional decoration — the takeaway in bold is what the reader carries away. The Sky-Ice band styling (full-width, 0.45" tall, `▶` glyph in `vision-blue` 14pt SemiBold + bold message in `ink` 12pt SemiBold) is fixed. The `▶` glyph is a diagrammatic marker — never replace it with text labels like "So What" / "시사점" / "결론" on the slide itself, even though we describe its meaning as "시사점" in this documentation.
7. **Zones 7 and 8 are mandatory.** Even on slides where the source is internal (e.g., "출처: SNUBH 내부 자료"), the source line must appear. Page number is always present. They never swap positions — source is always bottom-LEFT, page is always bottom-RIGHT.
8. **Body box is `12.50" wide × 3.55" tall`.** Memorize this dimension. Every chart, table, 3-column grid, 2-column compare, KPI strip, and diagram must fit inside it.

### Body diagram (Zone 5) layout patterns

The 12.50" × 3.55" body box accepts these standard patterns (pick one per slide — never mix):

| Pattern | Use when | Layout inside body box |
|---|---|---|
| **2-column compare** | Two contrasting concepts (e.g., 기존 vs AICON) | Two equal cards `w ≈ 6.05"`, gap 0.20", height 3.20" — left card Sky-Ice fill, right card Royal Blue or Sky-Mid fill |
| **Royal-Blue-header table** | Tabular comparison or breakdown | `data-table-blue-header` filling full 12.50" width, 0.42" header row, 0.55–0.62" body rows |
| **N-card strip (3/4/5/6 cards)** | Parallel items (e.g., 5 modules, 6 hospitals) | Equal cards `w = (12.50 − gap × (N−1)) / N`, gap 0.13", height 3.30–3.40" |
| **Process flow (3–6 stages)** | Sequential steps | Horizontal flow with arrow connectors, 0.80" tall stage cards |
| **KPI strip + supporting visual** | One headline metric set + chart/diagram | Top half (1.5"): 3–4 KPI tiles. Bottom half (2.0"): chart or diagram |
| **Diagram-centered** | Architecture, hierarchy, layered stack | Centered diagram with surrounding caption boxes, 12.00" × 3.30" |
| **Image + descriptions** | Map, screenshot, photo | Image on left (~6.50"w × 3.55"h) + description rows on right |

### Implementation helper — `addContentChassis()`

The pptxgenjs implementation should expose a single helper that emits Zones 1, 2, 3, 4, 6, 7, and 8 in one call, leaving Zone 5 (body) for the caller to fill. This guarantees the anatomy is consistent across the deck.

```javascript
// Build the 8-zone chassis in one call. Caller fills only Zone 5 (body box).
function addContentChassis(slide, {
  chapter,        // Zone 1 — e.g., "01 · 배경"
  headline,       // Zone 3 — single 개조식 key phrase (Korean) or terse phrase (English)
  subtitle,       // Zone 4 — one explanatory line
  soWhat,         // Zone 6 — bold takeaway message
  source,         // Zone 7 — italic source line
  page,           // { n, total } — Zone 8
  surface = "light", // "light" (white canvas) or "dark" (navy)
}) {
  const isLight = surface === "light";
  if (!isLight) slide.background = { color: C.visionNavy };

  // Zone 2 — SNUBH wordmark (Rule 2)
  addWordmark(slide, isLight ? "light" : "dark");

  // Royal Blue accent rule (between Zone 1 and Zone 3)
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.38, y: 0.55, w: 8.66, h: 0.04,
    fill: { color: C.visionBlue }, line: { color: C.visionBlue, width: 0 },
  });

  // Zone 1 — Chapter / TOC (top-LEFT)
  slide.addText(chapter, {
    x: 0.38, y: 0.33, w: 8.00, h: 0.30,
    fontFace: "Pretendard SemiBold", fontSize: 12, charSpacing: 1,
    color: isLight ? C.visionBlue : C.skyLight,
    align: "left", valign: "middle", margin: 0,
  });

  // Zone 3 — Headline / 중심문장
  slide.addText(headline, {
    x: 0.38, y: 1.10, w: 12.50, h: 0.85,
    fontFace: "Pretendard SemiBold", fontSize: 26,
    charSpacing: -1, lineSpacingMultiple: 1.20,
    color: isLight ? C.ink : C.onDark,
    align: "left", valign: "top", margin: 0,
  });

  // Zone 4 — Subtitle / 설명문장 (lifted to y: 1.49 — see Mandatory Rule 5, 2026-05-08 fourth revision)
  slide.addText(subtitle, {
    x: 0.38, y: 1.49, w: 12.50, h: 0.50,
    fontFace: "Pretendard", fontSize: 13.5,
    lineSpacingMultiple: 1.40,
    color: isLight ? C.slate : C.onDarkMuted,
    align: "left", valign: "top", margin: 0,
  });

  // Zone 6 — Implication / 시사점 message (bottom-CENTER band, Sky-Ice fill on light, navy-alt on dark)
  // y: 6.46 = legacy y: 6.30 + 0.16" (≈ 0.4 cm drop, applied 2026-05-10 to give the body diagram more breathing room).
  if (soWhat) {
    const bandFill = isLight ? C.skyIce : C.visionNavyAlt;
    slide.addShape(pres.shapes.RECTANGLE, {
      x: 0.38, y: 6.46, w: 12.50, h: 0.45,
      fill: { color: bandFill }, line: { color: bandFill, width: 0 },
    });
    // ▶ glyph — diagrammatic implication marker (replaces the prior "So What" / "시사점" text label).
    // Single character; bumped to 14pt so it reads at glance against the 0.45" tall band.
    slide.addText("▶", {
      x: 0.55, y: 6.46, w: 0.40, h: 0.45,
      fontFace: "Pretendard SemiBold", fontSize: 14,
      color: isLight ? C.visionBlue : C.skyLight,
      valign: "middle", align: "left", margin: 0,
    });
    slide.addText(soWhat, {
      x: 1.05, y: 6.46, w: 11.80, h: 0.45,
      fontFace: "Pretendard SemiBold", fontSize: 12,
      color: isLight ? C.ink : C.onDark,
      valign: "middle", align: "left", margin: 0,
    });
  }

  // Zone 7 — Source line (bottom-LEFT, italic) — y aligned with the page number (Zone 8) so both share y: 7.05.
  if (source) {
    slide.addText(source, {
      x: 0.38, y: 7.05, w: 11.00, h: 0.30,
      fontFace: "Pretendard", fontSize: 9, italic: true,
      color: isLight ? C.steel : C.onDarkMuted,
      align: "left", valign: "middle", margin: 0,
    });
  }

  // Zone 8 — Page number (bottom-RIGHT)
  if (page) {
    slide.addText(`${String(page.n).padStart(2, "0")} / ${String(page.total).padStart(2, "0")}`, {
      x: 11.80, y: 7.05, w: 1.20, h: 0.30,
      fontFace: "Pretendard Medium", fontSize: 9,
      color: isLight ? C.visionBlue : C.onDark,
      align: "right", valign: "middle", margin: 0,
    });
  }

  // Caller now adds Zone 5 (body diagram) inside x: 0.38, y: 2.09, w: 12.50, h: 3.55
}
```

### Worked example — slide-2 of the AICON deck (the canonical case)

```javascript
const s = pres.addSlide();
s.background = { color: C.canvas };
addContentChassis(s, {
  chapter: "01 · 배경",
  headline: "단일 AI 도입으로는 병원이 AX-ready가 되지 않는다",
  subtitle: "솔루션 단위 도입은 화면·계정·데이터 사일로를 만들 뿐 — RFP가 요구하는 ‘통합 의료서비스 모델’이 되지 못한다",
  soWhat: "AICON은 단일 AI 솔루션이 아니라, RFP가 요구하는 ‘통합 의료서비스 모델’의 운영 기반이다.",
  source: "출처: NIPA 공모안내서 p.7 / AICON_AX-Ready 과제계획서 v2 §3",
  page: { n: 2, total: 21 },
  surface: "light",
});

// Zone 5 — 2-column compare body diagram inside x:0.38, y:2.09, w:12.50, h:3.55
const colW = 6.05, colH = 3.20, colY = 2.19;

// Left card — Sky-Ice (기존: 단일 AI 솔루션 도입)
s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
  x: 0.38, y: colY, w: colW, h: colH, rectRadius: 0.12,
  fill: { color: C.skyIce }, line: { color: C.skyIce, width: 0 },
});
s.addText("기존: 단일 AI 솔루션 도입", {
  x: 0.58, y: colY + 0.20, w: colW - 0.40, h: 0.50,
  fontFace: "Pretendard SemiBold", fontSize: 18, color: C.slate,
  valign: "top", align: "left", margin: 0,
});
s.addText("• 솔루션마다 별도 화면·계정·로그인\n• EMR·PACS와의 표준 연계가 솔루션별로 상이\n• 도입 효과가 단발성 PoC에 머무름\n• 성과 측정·드리프트 모니터링 부재", {
  x: 0.58, y: colY + 0.85, w: colW - 0.40, h: colH - 1.00,
  fontFace: "Pretendard", fontSize: 13, lineSpacingMultiple: 1.45,
  color: C.ink, valign: "top", align: "left", margin: 0,
});

// Right card — Royal Blue (AICON: 병원 단위 AI 운영망)
s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
  x: 0.38 + colW + 0.20, y: colY, w: colW, h: colH, rectRadius: 0.12,
  fill: { color: C.visionBlue }, line: { color: C.visionBlue, width: 0 },
});
s.addText("AICON: 병원 단위 AI 운영망", {
  x: 0.58 + colW + 0.20, y: colY + 0.20, w: colW - 0.40, h: 0.50,
  fontFace: "Pretendard SemiBold", fontSize: 18, color: C.onDark,
  valign: "top", align: "left", margin: 0,
});
s.addText("• 환자 단위 타임라인으로 모든 AI 호출 통합\n• KR Core FHIR + MCP 표준 단일 게이트웨이\n• AICON-Ready 5단계 성숙도 진단으로 진척 가시화\n• 성과·드리프트·SaMD 거버넌스 내장", {
  x: 0.58 + colW + 0.20, y: colY + 0.85, w: colW - 0.40, h: colH - 1.00,
  fontFace: "Pretendard", fontSize: 13, lineSpacingMultiple: 1.45,
  color: C.onDark, valign: "top", align: "left", margin: 0,
});
```

### Anatomy compliance (anti-patterns to reject)

| Anti-pattern | Why it breaks the anatomy | Fix |
|---|---|---|
| Headline placed at `y: 1.65` instead of `y: 1.10` | Pushes the body box down and crushes Zone 5 | Restore Zone 3 to `y: 1.10` |
| Subtitle omitted, headline carries 2 sentences | Loses the claim/explanation distinction | Split into one-sentence headline + one-line subtitle |
| Source line in bottom-RIGHT, page number in bottom-LEFT | Reverses the bottom corners | Source is always bottom-LEFT, page is always bottom-RIGHT |
| Body content bleeds into `y: 6.46+` (overlaps 시사점 band) | Hides or crowds the takeaway | Resize/restructure body to fit `y: 2.09 → 5.64` |
| 시사점 band placed at the top of the body | Breaks the eye-flow (reader sees takeaway before evidence) | 시사점 lives at `y: 6.46`, ALWAYS below the body |
| Chapter ("01 · 배경") placed at center or right | Breaks the eye-flow start point | Chapter is always top-LEFT at `y: 0.33` |
| Two 시사점 bands stacked on one slide | Dilutes the takeaway | One 시사점 per slide |
| `"01 배경"` (no middle dot) or `"1) 배경"` | Breaks the chapter format convention | Always `"NN · {Section Name}"` |
| Zone 5 body content height < 2.0" | Leaves a "pool of white" between body and Zone 6 — bottom-heavy | Either expand the body diagram to fill ≥ 3.0" or convert the slide to a different type (cover, divider, closing) |

### When to skip the anatomy

The 8-zone anatomy applies to **content slides** only. The following slide types intentionally use different layouts:

- `title-cover-photo` / `title-cover-navy` — cover slides have their own rhythm (eyebrow at `y: 0.67`, hero at `y: 1.34`, footer at `y: 4.43`)
- `section-opener-blue-band` — section dividers may center the title vertically
- `palette-swatches` — the "메인 컬러" reference uses a different body layout
- `closing-navy-thanks` — closing slide centers the gratitude headline

For these four types, refer to the **Slide Type Library** section below. For everything else, the 8-zone anatomy is the answer.

## Color Tokens

### Brand & Primary

| Token | Hex | Use |
|---|---|---|
| `vision-blue` | `0047BA` | **Royal SNUBH Blue** — primary brand accent. Section heads, table header rows, primary CTA fill, wordmark on light canvas, KPI numbers |
| `vision-blue-alt` | `1B47BA` | Royal-blue variant for hover/pressed-equivalent emphasis |
| `vision-navy` | `001F63` | **Deep SNUBH Navy** — full-bleed hero band on cover/divider/closing, chapter dividers |
| `vision-navy-alt` | `0F1F64` | Deep-navy variant for promotional bands or footer strips |

### Accent Sky Spectrum

| Token | Hex | Use |
|---|---|---|
| `sky-mid` | `48A1E1` | Mid sky-blue — secondary accent, callout fills, chart series |
| `sky-light` | `8ABCE7` | Light sky-blue — UPPERCASE eyebrow color on dark covers, soft highlight, thin accent rules above footer blocks |
| `sky-tint` | `C8E0F4` | Pale sky tint — alternating table rows, subtle card surface |
| `sky-ice` | `E6F1FA` | Pale ice tint — softest card / background tone, primary table-body row fill |

### Surface

| Token | Hex | Use |
|---|---|---|
| `canvas` | `FFFFFF` | Page background, primary card surface, body text on dark hero |
| `surface-soft` | `F4F7FB` | Optional quieter section division (inferred from sibling skill conventions) |
| `hairline` | `D6E3EE` | 1pt borders and primary dividers on white canvas (inferred — verify against template) |

### Text / Ink

| Token | Hex | Use |
|---|---|---|
| `ink` | `000000` | Primary headlines and body text on white canvas |
| `slate` | `4B5563` | Secondary body text (inferred — verify) |
| `steel` | `6B7280` | Tertiary, captions (inferred — verify) |
| `on-dark` | `FFFFFF` | White text on Deep Navy or photo hero |
| `on-dark-muted` | `B7CDE5` | Reduced-opacity white-with-blue-cast on dark surfaces (inferred) |

### Semantic

| Token | Hex | Use |
|---|---|---|
| `semantic-success` | `0F7B3D` | Confirmation green — KPI positive deltas, table check marks |
| `semantic-warning` | `D97706` | Mid-priority alerts (orange) |
| `semantic-error` | `D03A3A` | Validation errors (red) |

## Typography Hierarchy

All sizes assume a 13.333" × 7.5" `LAYOUT_WIDE` slide. Sizes are converted from the official template's EMU half-point values (sz=6000 → 60pt, sz=3300 → 33pt, etc.) and rounded for slide-comfortable proportions.

| Role | Size (pt) | Weight | charSpacing | lineSpacingMultiple | Use |
|---|---|---|---|---|---|
| Cover Hero | 60 | 700 (Bold via `bold: true`) | -1 | 1.10 | Cover MAIN TITLE — the sole place Bold/700 is invoked. Two lines max |
| Cover Eyebrow | 33 | 700 (Bold via `bold: true`) | 0 | 1.10 | Cover UPPERCASE SUBTITLE in `sky-light` (`8ABCE7`) |
| Display LG | 44 | 600 (SemiBold) | -1 | 1.10 | Section-opener centered headlines, closing thanks |
| Heading 1 | 30 | 600 | -1 | 1.20 | Two-column vision-statement headlines, page-level titles |
| Heading 2 | 20 | 600 | 0 | 1.30 | **Numbered section head** (`3. 소제목 자리입니다`) in `vision-blue` — SIGNATURE pattern |
| Heading 3 | 16 | 600 | 0 | 1.35 | Card titles, sub-section labels |
| Heading 4 | 14 | 600 | 0 | 1.40 | Tag-chip labels, callout titles |
| Body MD | 14 | 400 | 0 | 1.40 | Primary body — `lineSpacingMultiple: 1.40` (tighter than Notion sibling) |
| Body MD Medium | 14 | 500 (Medium) | 0 | 1.40 | Body emphasis — `fontFace: "Pretendard Medium"` |
| Body SM | 12 | 400 | 0 | 1.40 | Secondary body, two-column vision body, table cells |
| Footer / Byline | 16 | 500 (Medium) | 0 | 1.20 | Cover date + name footer (the official template uses sz=1600 Medium) |
| Caption | 10 | 600 | 0 | 1.30 | Palette-swatch hex captions, badge labels |
| Page Number | 9 | 500 | 0 | 1.30 | Bottom-right page number in `vision-blue` |
| Source Line | 9 | 400 (italic) | 0 | 1.30 | Bottom-left italic muted source attribution |

### Principles

- **The cover hero (60pt) is the only Bold/700 invocation in the entire system.** Every other headline tier uses Pretendard SemiBold (weight 600) via `fontFace: "Pretendard SemiBold"`. Going to Bold elsewhere makes content slides feel aggressive; the official template carefully reserves Bold for the cover.
- **Negative letter-spacing on display sizes** (-1 at 30pt+, 0 at body). Cap at -1 for Korean-dominant strings.
- **Body leading 1.40** — tighter than the Notion sibling's 1.55. This is a corporate-vision deck, not a documentation surface.
- **Numbered section heads in 20pt SemiBold `vision-blue`** are the template's signature content-head pattern. Always render as `"N. {label}"` with a literal period and space.

### Korean Multi-Line Title Handling (CRITICAL)

Mandatory rules for Korean display headlines (any text ≥ 20pt with Korean):

1. Always set `lineSpacingMultiple` explicitly per the table above. For multi-line Korean covers, target **1.05–1.10**.
2. Cap `charSpacing` at `-1` for Korean-dominant strings. Use `-2` only for Latin-only display copy.
3. Size cap: **60pt on cover** (one or two lines), **40pt on content slides** (multi-line).
4. Use `fontFace: "Pretendard SemiBold"` for content headlines and `fontFace: "Pretendard"` + `bold: true` for the cover hero only.

```javascript
// ✅ CORRECT — Korean-friendly content section head
slide.addText("3. 추진 전략과 단계별 로드맵", {
  x: 0.38, y: 1.65, w: 9.00, h: 0.55,
  fontFace: "Pretendard SemiBold", fontSize: 20,
  charSpacing: 0, lineSpacingMultiple: 1.30,
  color: "0047BA", align: "left", valign: "middle", margin: 0,
});
```

## Layout & Spacing

- **Slide dimensions:** `LAYOUT_WIDE` → 13.333" × 7.5" (1920 × 1080 px)
- **Margins:**
  - **Chrome edge** (eyebrow strip, wordmark, page number): `0.38"` from left edge — matches the official template's `x=344941 EMU`.
  - **Content edge** (body text, hero, content blocks): `0.60"` from left edge — matches `x=551884 EMU`.
  - **Top wordmark anchor:** `y: 0.30"`, fixed.
  - **Bottom safe zone:** content cards must end above `y: 6.46"` (where the 시사점 band starts). The bottom strip at `y: 7.05`–`y: 7.35` is reserved for the source line + page number — both share the same baseline (Zone 7 vertically aligned with Zone 8).
- **Section padding (between major content blocks within a slide):** `0.50"` – `0.70"`
- **Card internal padding:** `0.30"` (small) / `0.40"` (medium) / `0.50"` (large feature panels)
- **Inter-card gap on grids:** `0.20"` for 3-up grids, `0.16"` for 4-up
- **Whitespace philosophy:** A vision deck breathes. Generous whitespace around the cover hero and section heads makes the corporate register read as confident-not-aggressive. Do not crowd content cards into the bottom half — the official template leaves the lower third of content slides intentionally empty to balance the top-anchored eyebrow and headline.

## Vertical Composition Discipline (CRITICAL)

The slide is **7.5" tall** — significantly taller than the 5.625" canvas of the Notion sibling skill. The vertical rhythm is more generous, but the same discipline applies: every content slide follows a fixed top-anchored rhythm so the reader's eye never has to re-learn the layout.

**Standard vertical rhythm for content slides (light or dark):**

| Element | y-position | Notes |
|---|---|---|
| Wordmark (top-right) | `y: 0.30` | Fixed, never moves |
| Eyebrow strip / chapter mark | `y: 0.55` | Section/chapter label, optional Royal Blue accent rule |
| Slide headline (Heading 1/2) | `y: 1.00` – `1.65` | Pulled UP to top-anchor the slide |
| Subtitle / one-line body | `y: 2.10` | Tight gap below headline |
| Content block start | `y: 2.50` – `2.80` | Lift varies by content type (see table below) |
| Source line (bottom-LEFT, italic muted) | `y: 7.05` | 9pt italic in `steel` — vertically aligned with the page number |
| Page number (bottom-RIGHT) | `y: 7.05` | 9pt Medium in `vision-blue` — never bottom-left |

**Lift by content type:**

| Content type | Recommended y-start | Why |
|---|---|---|
| Numbered section head + body (slide-7 pattern) | `y: 2.20` | Body sits tight under the 20pt royal-blue head |
| Two-column vision statement (영문/국문) | `y: 2.13` | Matches the official template's exact y-position |
| KPI numbers (30pt+) | `y: 2.80` – `3.00` | Tall numbers need vertical breathing room above |
| Palette-swatch grid (4–6 swatches) | `y: 3.25` | Matches the "메인 컬러" slide y-position (`y=2970757 EMU`) |
| Data table (blue header + body rows) | `y: 2.40` – `2.60` | Header row needs immediate visibility under headline |
| 3-up content card grid | `y: 2.50` – `2.70` | Cards balance with the headline-and-subtitle stack above |
| Bullet list / documentation | `y: 2.20` – `2.40` | Compact text content |

**Cover slide exception.** The cover ignores the standard rhythm:

| Element | y-position | Notes |
|---|---|---|
| Wordmark (top-right) | `y: 0.30` | Fixed |
| Eyebrow (33pt sky-light UPPERCASE) | `y: 0.67` | Matches `y=615307 EMU` from the official template |
| Hero (60pt white Bold, 1–2 lines) | `y: 1.34` | Matches `y=1224370 EMU` |
| Sky-blue accent rule (0.67"×0.04") | `y: 4.24` | Thin horizontal divider above footer |
| Date + byline footer (16pt Medium white) | `y: 4.43` | Matches `y=4054942 EMU` |

## Shape Geometry

The Vision template's geometry is sharper than the Notion sibling. Hero bands and palette swatches stay flat (radius 0); chrome (buttons, eyebrow strips, inputs) sits at 8pt; cards at 12pt; large feature panels at 16pt; only status badges and pill tabs use full-pill radius.

| Element | Treatment |
|---|---|
| **Hero bands** (cover navy, chapter divider, closing) | NO radius — full-bleed flat surface |
| **Palette swatches** ("메인 컬러" slide) | NO radius — hard-cornered color blocks |
| **Buttons (ALL CTAs)** | `ROUNDED_RECTANGLE` with `rectRadius: 0.08` — 8pt rectangle, **NOT a pill** |
| **Eyebrow strips / accent rules** | NO radius — flat |
| **Cards (content, table cells)** | `ROUNDED_RECTANGLE` with `rectRadius: 0.12` (12pt) |
| **Larger feature panels** | `rectRadius: 0.16` (16pt) |
| **Tag chips (small inline)** | `rectRadius: 0.04` – `0.06` (4–6pt) |
| **Inputs (text fields, search bars)** | `rectRadius: 0.08` (8pt — same as buttons) |
| **Status badges, pill tabs** | `OVAL` or `rectRadius: 0.20`+ (full pill — RESERVED for status only) |
| **Dividers** | 1pt `LINE` in `hairline` (`D6E3EE`) on light, `sky-light` (`8ABCE7`) at low opacity on dark |

The radius vocabulary works on a **0 / 4 / 6 / 8 / 12 / 16 / pill** rhythm. The sharp-corner default for hero bands and palette swatches is the Vision template's distinguishing geometric move — softening these into rounded shapes breaks the corporate register.

## Slide Type Library

### 1. `title-cover-photo` — SIGNATURE

The deck's signature opening: a full-bleed photographic background carrying the SNUBH brand atmosphere (clinical scene, hospital exterior, research lab, etc.) with the eyebrow + hero stack anchored top-left.

- Background: full-bleed image at `x: 0, y: 0, w: 13.333, h: 7.5`
- Wordmark top-right in **white** (rule 2)
- 33pt UPPERCASE eyebrow (`SUBTITLE` placeholder) in `sky-light` (`8ABCE7`) at `y: 0.67`, `x: 0.60`
- 60pt **Pretendard Bold** white hero (1–2 lines) at `y: 1.34`, `x: 0.60`, line-spacing 67pt (`lineSpacingMultiple: 1.10`)
- Sky-blue accent rule (0.67"×0.04") at `y: 4.24`, `x: 0.60` in `sky-light`
- 16pt Pretendard Medium white footer at `y: 4.43`, `x: 0.60` — typically two stacked lines (date + name OR organization)
- **One per deck maximum** (Rule 5)

### 2. `title-cover-navy` — alternate

Same anatomy as `title-cover-photo` but with a solid `vision-navy` (`001F63`) full-bleed background instead of a photo. Use when no appropriate photo is supplied or for chapter dividers within the deck. Typography rhythm is identical.

### 3. `section-opener-blue-band`

White-canvas section opener with a Royal Blue accent strip at the top:

- Background: `canvas` (`FFFFFF`)
- Wordmark top-right in `vision-blue`
- Optional 0.04"-tall `vision-blue` accent rule at `y: 0.55`, `x: 0.60` – `9.00`
- Centered or left-aligned 30pt SemiBold `vision-blue` title at `y: 1.00` (left-align) or `y: 2.50` (center, full-bleed)
- Optional 14pt Pretendard Regular subtitle in `ink` below

### 4. `content-two-column` — the "영문 / 국문" pattern

The deck's vision-statement layout, mirroring slide 3 of the official template:

- Background: `canvas`
- Wordmark top-right in `vision-blue`
- Header strip at `y: 0.33`, `x: 0.38` — eyebrow (UPPERCASE 12pt SemiBold in `vision-blue`) + 30pt SemiBold black title
- Two equal columns at `y: 2.13`:
  - Column 1 left edge: `x: 1.55`, width: ~5.10"
  - Column 2 left edge: `x: 8.43`, width: ~5.10"
- Each column: 20pt SemiBold sub-headline in `vision-blue` (e.g., `영문` / `국문`) + 12pt Regular body in `ink` with `lineSpacingMultiple: 1.40`

### 5. `content-section-numbered` — slide-7 pattern

The deck's most-used content layout for body-heavy slides:

- Background: `canvas`
- Wordmark top-right in `vision-blue`
- Top eyebrow strip at `y: 0.33`, `x: 0.38` — chrome strip ~8.66" wide
- **Numbered section head** at `y: 1.65`, `x: 0.38` — 20pt Pretendard SemiBold in `vision-blue`, formatted as `"N. {label}"`
- 14pt Pretendard Regular body paragraph at `y: 2.22`, `x: 0.65` — `lineSpacingMultiple: 1.40`
- Optional `data-table-blue-header` or supporting visual below body

### 6. `palette-swatches` — memorialize the "메인 컬러" slide

Reference slide showing the official Vision palette as flat color swatches:

- Background: `canvas`
- 30pt SemiBold black title `메인 컬러` at `y: 0.33`, `x: 0.38`
- 4–6 hard-cornered (`rectRadius: 0`) color swatches at `y: 3.25`:
  - Each swatch: 1.56" wide × 1.59" tall, gap `0.13"` between (matches official template's `cx=1430363 EMU`, gap derived from `x` deltas of 1538749 EMU)
  - Swatch fills (left → right): `0047BA` → `48A1E1` → `8ABCE7` → `001F63` → optional 5th/6th tint
- Hex code caption beneath each swatch in 10pt Pretendard SemiBold `ink`

### 7. `data-table-blue-header`

Comparison or breakdown table built around a Royal Blue header row:

- Background: `canvas`
- Table header row: `vision-blue` (`0047BA`) fill, white text in 12pt Pretendard SemiBold, row height ~0.40"
- Table body rows: alternating `canvas` (`FFFFFF`) and `sky-ice` (`E6F1FA`) fills, 12pt Pretendard Regular `ink` text, row height ~0.36"
- Cell padding: `0.10"` × `0.18"`
- Hairline row dividers in `hairline` (`D6E3EE`) at 0.5pt, no vertical dividers (rely on column spacing)
- Optional emphasis row: `sky-tint` (`C8E0F4`) fill with 12pt Pretendard SemiBold

### 8. `closing-navy-thanks`

Solid Deep Navy hero closing:

- Background: `vision-navy` (`001F63`) full-bleed
- Wordmark top-right in **white**
- Centered 44pt Pretendard SemiBold white headline at `y: 3.00` (e.g., `감사합니다.`, `Thank You.`)
- 14pt Pretendard Medium attribution centered at `y: 4.40` in `on-dark-muted`
- Optional 0.04"-tall `sky-light` accent rule centered at `y: 4.10`, width 1.0"

## Implementation Recipe (pptxgenjs)

```javascript
const pptxgen = require("pptxgenjs");
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333" × 7.5" — required

// ----- Color tokens -----
const C = {
  visionBlue: "0047BA",
  visionBlueAlt: "1B47BA",
  visionNavy: "001F63",
  visionNavyAlt: "0F1F64",
  skyMid: "48A1E1",
  skyLight: "8ABCE7",
  skyTint: "C8E0F4",
  skyIce: "E6F1FA",
  canvas: "FFFFFF",
  surfaceSoft: "F4F7FB",
  hairline: "D6E3EE",
  ink: "000000",
  slate: "4B5563",
  steel: "6B7280",
  onDark: "FFFFFF",
  onDarkMuted: "B7CDE5",
  semanticSuccess: "0F7B3D",
  semanticWarning: "D97706",
  semanticError: "D03A3A",
};

// ----- Reusable wordmark (Rule 2) -----
function addWordmark(slide, surface /* "light" | "dark" */) {
  const c = surface === "light" ? C.visionBlue : C.onDark;
  slide.addText([
    { text: "SNUBH ", options: { fontFace: "Pretendard SemiBold", fontSize: 11, charSpacing: 0, color: c } },
    { text: "분당서울대학교병원", options: { fontFace: "Pretendard SemiBold", fontSize: 10, charSpacing: -1, color: c } },
  ], {
    x: 9.40, y: 0.30, w: 3.50, h: 0.32,
    align: "right", valign: "middle", margin: 0,
  });
}

// ----- Photo-cover hero (Slide type 1) -----
function addCoverPhoto(slide, { eyebrow, headline, footerLines, imagePath }) {
  // Full-bleed photo
  slide.addImage({ path: imagePath, x: 0, y: 0, w: 13.333, h: 7.5 });
  addWordmark(slide, "dark");

  // 33pt UPPERCASE sky-light eyebrow
  slide.addText(eyebrow.toUpperCase(), {
    x: 0.60, y: 0.67, w: 9.00, h: 0.55,
    fontFace: "Pretendard", bold: true, fontSize: 33,
    charSpacing: 0, lineSpacingMultiple: 1.10,
    color: C.skyLight, align: "left", valign: "top", margin: 0,
  });

  // 60pt Pretendard Bold white hero
  slide.addText(headline, {
    x: 0.60, y: 1.34, w: 9.00, h: 1.85,
    fontFace: "Pretendard", bold: true, fontSize: 60,
    charSpacing: -1, lineSpacingMultiple: 1.10,
    color: C.onDark, align: "left", valign: "top", margin: 0,
  });

  // Sky-blue accent rule above footer
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.60, y: 4.24, w: 0.67, h: 0.04,
    fill: { color: C.skyLight }, line: { color: C.skyLight, width: 0 },
  });

  // 16pt Medium white footer (date + byline)
  slide.addText(footerLines.join("\n"), {
    x: 0.60, y: 4.43, w: 9.00, h: 1.55,
    fontFace: "Pretendard Medium", fontSize: 16,
    charSpacing: 0, lineSpacingMultiple: 1.20,
    color: C.onDark, align: "left", valign: "top", margin: 0,
  });
}

// ----- Solid-navy cover (Slide type 2) -----
function addCoverNavy(slide, { eyebrow, headline, footerLines }) {
  slide.background = { color: C.visionNavy };
  addWordmark(slide, "dark");
  // Same eyebrow + hero + accent rule + footer placement as addCoverPhoto, minus the image
  slide.addText(eyebrow.toUpperCase(), {
    x: 0.60, y: 0.67, w: 9.00, h: 0.55,
    fontFace: "Pretendard", bold: true, fontSize: 33,
    color: C.skyLight, align: "left", valign: "top", margin: 0,
  });
  slide.addText(headline, {
    x: 0.60, y: 1.34, w: 9.00, h: 1.85,
    fontFace: "Pretendard", bold: true, fontSize: 60,
    charSpacing: -1, lineSpacingMultiple: 1.10,
    color: C.onDark, align: "left", valign: "top", margin: 0,
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.60, y: 4.24, w: 0.67, h: 0.04,
    fill: { color: C.skyLight }, line: { color: C.skyLight, width: 0 },
  });
  slide.addText(footerLines.join("\n"), {
    x: 0.60, y: 4.43, w: 9.00, h: 1.55,
    fontFace: "Pretendard Medium", fontSize: 16,
    color: C.onDark, align: "left", valign: "top", margin: 0,
  });
}

// ----- Numbered section head + body (Slide type 5 — slide-7 pattern) -----
function addNumberedSection(slide, { number, title, body, sourceLine }) {
  slide.background = { color: C.canvas };
  addWordmark(slide, "light");

  // Top eyebrow chrome strip (thin Royal Blue rule)
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0.38, y: 0.55, w: 8.66, h: 0.04,
    fill: { color: C.visionBlue }, line: { color: C.visionBlue, width: 0 },
  });

  // 20pt SemiBold Royal Blue numbered head
  slide.addText(`${number}. ${title}`, {
    x: 0.38, y: 1.65, w: 9.00, h: 0.55,
    fontFace: "Pretendard SemiBold", fontSize: 20,
    charSpacing: 0, lineSpacingMultiple: 1.30,
    color: C.visionBlue, align: "left", valign: "middle", margin: 0,
  });

  // 14pt Regular body paragraph
  slide.addText(body, {
    x: 0.65, y: 2.22, w: 12.00, h: 4.30,
    fontFace: "Pretendard", fontSize: 14,
    charSpacing: 0, lineSpacingMultiple: 1.40,
    color: C.ink, align: "left", valign: "top", margin: 0,
  });

  // Source line (bottom-left, italic muted) — y aligned with the page number (Zone 8) at y: 7.05.
  if (sourceLine) {
    slide.addText(sourceLine, {
      x: 0.38, y: 7.05, w: 8.00, h: 0.30,
      fontFace: "Pretendard", fontSize: 9, italic: true,
      color: C.steel, align: "left", valign: "middle", margin: 0,
    });
  }

  // Page number (bottom-right)
  slide.addText("01", {
    x: 12.30, y: 7.05, w: 0.70, h: 0.30,
    fontFace: "Pretendard Medium", fontSize: 9,
    color: C.visionBlue, align: "right", valign: "middle", margin: 0,
  });
}

// ----- Two-column vision statement (Slide type 4 — 영문/국문) -----
function addTwoColumnVision(slide, { eyebrow, title, leftLabel, leftBody, rightLabel, rightBody }) {
  slide.background = { color: C.canvas };
  addWordmark(slide, "light");

  // Header eyebrow + title
  slide.addText(eyebrow.toUpperCase(), {
    x: 0.38, y: 0.33, w: 8.00, h: 0.30,
    fontFace: "Pretendard SemiBold", fontSize: 12, charSpacing: 1,
    color: C.visionBlue, align: "left", valign: "middle", margin: 0,
  });
  slide.addText(title, {
    x: 0.38, y: 0.70, w: 8.00, h: 0.55,
    fontFace: "Pretendard SemiBold", fontSize: 30,
    charSpacing: -1, lineSpacingMultiple: 1.20,
    color: C.ink, align: "left", valign: "top", margin: 0,
  });

  // Left column (영문)
  slide.addText(leftLabel, {
    x: 1.55, y: 2.13, w: 5.10, h: 0.50,
    fontFace: "Pretendard SemiBold", fontSize: 20,
    color: C.visionBlue, align: "left", valign: "middle", margin: 0,
  });
  slide.addText(leftBody, {
    x: 1.55, y: 2.75, w: 5.10, h: 4.00,
    fontFace: "Pretendard", fontSize: 12,
    lineSpacingMultiple: 1.40,
    color: C.ink, align: "left", valign: "top", margin: 0,
  });

  // Right column (국문)
  slide.addText(rightLabel, {
    x: 8.43, y: 2.13, w: 5.10, h: 0.50,
    fontFace: "Pretendard SemiBold", fontSize: 20,
    color: C.visionBlue, align: "left", valign: "middle", margin: 0,
  });
  slide.addText(rightBody, {
    x: 8.43, y: 2.75, w: 5.10, h: 4.00,
    fontFace: "Pretendard", fontSize: 12,
    lineSpacingMultiple: 1.40,
    color: C.ink, align: "left", valign: "top", margin: 0,
  });
}

// ----- Palette-swatch reference (Slide type 6) -----
function addPaletteSwatches(slide, { title, swatches /* [{hex, label}] */ }) {
  slide.background = { color: C.canvas };
  addWordmark(slide, "light");

  slide.addText(title || "메인 컬러", {
    x: 0.38, y: 0.33, w: 8.00, h: 0.55,
    fontFace: "Pretendard SemiBold", fontSize: 30,
    color: C.ink, align: "left", valign: "top", margin: 0,
  });

  const swatchW = 1.56, swatchH = 1.59, gap = 0.13;
  const startX = 1.68, swatchY = 3.25;
  swatches.forEach((sw, i) => {
    const x = startX + i * (swatchW + gap);
    slide.addShape(pres.shapes.RECTANGLE, {
      x, y: swatchY, w: swatchW, h: swatchH,
      fill: { color: sw.hex }, line: { color: sw.hex, width: 0 }, // hard corners
    });
    slide.addText(`#${sw.hex}`, {
      x, y: swatchY + swatchH + 0.10, w: swatchW, h: 0.30,
      fontFace: "Pretendard SemiBold", fontSize: 10,
      color: C.ink, align: "center", valign: "top", margin: 0,
    });
    if (sw.label) {
      slide.addText(sw.label, {
        x, y: swatchY + swatchH + 0.45, w: swatchW, h: 0.25,
        fontFace: "Pretendard", fontSize: 9,
        color: C.steel, align: "center", valign: "top", margin: 0,
      });
    }
  });
}

// ----- Worked example: cover slide -----
const s1 = pres.addSlide();
addCoverNavy(s1, {
  eyebrow: "SNUBH Vision 2030",
  headline: "AI Native 병원,\n지금이 변곡점.",
  footerLines: ["2026.05.05", "정세영 · 분당서울대학교병원"],
});

pres.writeFile({ fileName: "snubh-vision-deck.pptx" });
```

## Components

### Buttons

**`button-primary`** — signature Royal Blue rectangular CTA — the dominant action
- Background `vision-blue` (`0047BA`), text white, **Button label (11pt / 500 / Pretendard Medium)**, padding 0.10" × 0.18", height 0.44", `rectRadius: 0.08` (8pt — NOT pill).
- Used on every surface (white canvas, navy hero, photo cover).
- Width sizing rule: 1–2 word labels → `w: 1.50–1.70"`; 2–3 word labels → `w: 1.80–2.00"`; longer labels → measure and add 0.20" on each side.

**`button-dark`** — Deep Navy rectangular CTA on light backgrounds
- Background `vision-navy` (`001F63`), text white, same geometry as `button-primary`.
- Use for utility surfaces where the Royal Blue would feel too brand-heavy.

**`button-secondary`** — outlined rectangular for secondary actions
- Background transparent, text `ink`, 1pt `hairline` border, same geometry as `button-primary`.

**`button-secondary-on-dark`** — outlined button on Deep Navy or photo hero
- Background transparent, text `on-dark`, 1pt `on-dark-muted` border, same geometry.

**`button-ghost`** — quieter ghost button
- Background transparent, text `ink`, **0.34" height**, padding 0.08" × 0.12", `rectRadius: 0.06`.

### Cards & Containers

**`card-base`** — standard content card
- Background `canvas`, `rectRadius: 0.12` (12pt), padding 0.32", border 1pt `hairline`.

**`card-feature`** — feature card with larger padding
- Background `canvas`, `rectRadius: 0.12`, padding 0.50", border 1pt `hairline`.

**`card-tinted-ice`** — pale-ice tinted card
- Background `sky-ice` (`E6F1FA`), `rectRadius: 0.12`, padding 0.40". NO border — the tint provides separation.

**`card-tinted-sky`** — pale-sky tinted card
- Background `sky-tint` (`C8E0F4`), `rectRadius: 0.12`, padding 0.40". NO border.

**`card-feature-blue`** — Royal Blue emphasis card (use sparingly, max 1 per slide)
- Background `vision-blue`, text white, `rectRadius: 0.12`, padding 0.50".

### Section Bands & Eyebrow Strips

**`eyebrow-strip-blue`** — thin horizontal Royal Blue accent rule
- Height 0.04" (≈ 3pt), background `vision-blue`, no border, no radius.
- Place at `y: 0.55, x: 0.38, w: 8.66` for content slides, or `y: 4.24, x: 0.60, w: 0.67` for the cover footer accent.

**`section-band-navy`** — full-bleed Deep Navy chapter divider
- Height = full slide height (7.5"), background `vision-navy`, no border, no radius.

### Tables

**`table-blue-header`** — comparison/breakdown table with Royal Blue header
- Header row: background `vision-blue`, text white, 12pt Pretendard SemiBold, row height ~0.40".
- Body rows: alternating `canvas` and `sky-ice` fills, 12pt Pretendard Regular `ink` text.
- Cell padding 0.10" × 0.18", hairline row dividers in `hairline` at 0.5pt, no vertical dividers.
- Optional emphasis row: `sky-tint` fill with 12pt Pretendard SemiBold.

### Tag Chips

**`tag-chip-blue`** — soft Royal Blue tag chip
- Background `sky-ice` (`E6F1FA`), text `vision-blue` at 10pt Pretendard SemiBold, `rectRadius: 0.06` (6pt — soft rectangle, NOT pill), padding 0.02" × 0.10".
- **Width sizing rule for UPPERCASE tags:** allocate `w = (label.length × 0.105) + 0.24` inches.

**`tag-chip-sky`** — alternate pale-sky tag chip
- Background `sky-tint` (`C8E0F4`), text `vision-navy`, same geometry as `tag-chip-blue`.

### Page Number & Source Line

**`page-number`** — bottom-right page indicator
- Position `x: 12.30, y: 7.05, w: 0.70, h: 0.30`, right-aligned.
- Typography 9pt Pretendard Medium in `vision-blue` on light, `on-dark` on dark.
- Format: `01`, `02`, ... (zero-padded two-digit).

**`source-line`** — bottom-left attribution (vertically aligned with the page number)
- Position `x: 0.38, y: 7.05, w: 8.00, h: 0.30`, left-aligned.
- Typography 9pt Pretendard italic in `steel` on light, `on-dark-muted` on dark.

### Decoration

**`palette-swatch`** — flat color block for the "메인 컬러" reference slide
- 1.56" × 1.59" hard-cornered rectangle, `rectRadius: 0`, fill = brand hex, no border.
- Hex caption beneath in 10pt Pretendard SemiBold `ink`, optional 9pt Pretendard label below.

## Do's and Don'ts

### Do

- DO use Royal Blue (`0047BA`) as the dominant brand accent across section heads, table headers, primary CTAs, and the SNUBH wordmark on light canvas.
- DO pair Royal Blue with Deep Navy (`001F63`) as the dominant hero surface color.
- DO render the dual `SNUBH 분당서울대학교병원` wordmark as a single rich-text run on every slide.
- DO use `LAYOUT_WIDE` (13.333" × 7.5") only — never `LAYOUT_16x9` (10 × 5.625").
- DO use Pretendard Bold (700) for the cover hero (60pt) — this is the single Bold/700 invocation in the system.
- DO use Pretendard SemiBold (600) for every other headline tier (44pt → 14pt).
- DO use Pretendard Medium (500) for date/byline, button labels, and page numbers.
- DO use Pretendard Regular (400) at `lineSpacingMultiple: 1.40` for body.
- DO render numbered section heads as `"N. {label}"` in 20pt SemiBold `vision-blue` — the template's signature content-head pattern.
- DO use hard corners (`rectRadius: 0`) for hero bands and palette swatches.
- DO use 8pt rectangle buttons (`rectRadius: 0.08`) — never pills outside of status badges.
- DO place a sky-blue (`8ABCE7`) accent rule above the cover footer — it's part of the cover signature.
- DO cap Korean display headlines at 60pt (cover) and 40pt (multi-line content).
- DO position page numbers at the bottom-RIGHT, never bottom-left.
- DO use sky-ice (`E6F1FA`) and sky-tint (`C8E0F4`) for alternating table rows.

### Don't

- DON'T use any typeface other than Pretendard / Pretendard SemiBold / Pretendard Medium. No Inter, no Noto Sans KR, no Calibri, no Arial, no Helvetica, no system-ui.
- DON'T mix Notion purple (`6940B7`) into a Vision-style deck — that is the sibling skill's signature.
- DON'T introduce a second photo-cover within a single deck (Rule 5).
- DON'T set `bold: true` on content section heads — use `fontFace: "Pretendard SemiBold"` instead.
- DON'T use pill buttons (`rectRadius: 0.20`+) outside of status badges and pill tabs.
- DON'T round palette swatches or hero bands — they are flat-cornered by design.
- DON'T use sky tints (`48A1E1`, `8ABCE7`) as a primary CTA fill or hero band — they are accent-only.
- DON'T use `lineSpacingMultiple: 1.55` (Notion's documentation register) on body — Vision body sits at `1.40`.
- DON'T omit the dual SNUBH wordmark from any slide.
- DON'T separate "SNUBH" and "분당서울대학교병원" into two `addText` calls — they MUST be a single rich-text array.
- DON'T size "분당서울대학교병원" the same as "SNUBH" — the Korean clarifier sits at ~91% (10pt vs 11pt) for visual hierarchy.
- DON'T use `fontSize: 80` or larger — the cover hero caps at 60pt to match the official template.
- DON'T use `charSpacing: -2` or below on Korean text. Cap at `-1` (or `0`).
- DON'T let content cards drift below `y: 6.46` — that y is the top edge of the 시사점 band, and the area below is reserved for the band + source line + page number (Zone 7 and Zone 8 share `y: 7.05`).
- DON'T position page numbers at the bottom-LEFT — that's the source-line position.

## QA Checklist

Before declaring a deck complete:

### A. Canonical 8-Zone Anatomy (content slides)

For every slide that is not a cover, section divider, palette reference, or closing:

A1. Is **Zone 1 (Chapter / TOC)** at top-LEFT (`x: 0.38, y: 0.33`), formatted `"NN · {Section}"` with literal middle dot, in `vision-blue` SemiBold 12pt?
A2. Is **Zone 2 (SNUBH wordmark)** at top-RIGHT (`x: 9.40, y: 0.30`), single rich-text run, mint-blue on light / white on dark?
A3. Is **Zone 3 (Headline / 중심문장)** at `y: 1.10`, ≤ 2 lines, Pretendard SemiBold 24–28pt with `charSpacing: -1` and `lineSpacingMultiple: 1.20`, and — when written in Korean — a **개조식 key phrase** ending in a noun or `-함 / -됨 / -임` (Rule 7)? Never `-합니다`, never `-다` plain form.
A4. Is **Zone 4 (Subtitle / 설명문장)** at `y: 1.49`, one explanatory line, Pretendard 13–14pt in `slate` color, and — when written in Korean — a **full sentence in `합니다`체** ending in `-합니다 / -됩니다 / -입니다` (Rule 7)? Never `-다` plain form, never 개조식 noun-ending, never `-요`.
A5. Is **Zone 5 (Body diagram)** entirely inside `y: 2.09` → `y: 5.64` (3.55" tall, 12.50" wide)? No bleed above `y: 2.04` or below `y: 5.68`?
A6. Is **Zone 6 (Implication / 시사점 message)** at `y: 6.46`, full-width Sky-Ice band 0.45" tall, with the `▶` glyph (NOT a "So What" / "시사점" text label) in `vision-blue` 14pt SemiBold + bold message in `ink` 12pt SemiBold?
A7. Is **Zone 7 (Source line)** at bottom-LEFT (`x: 0.38, y: 7.05`), italic, 9pt, in `steel` — and **vertically aligned with Zone 8** (Zone 7 and Zone 8 share the same y)?
A8. Is **Zone 8 (Page number)** at bottom-RIGHT (`x: 11.80, y: 7.05`), Pretendard Medium 9pt, format `"NN / NN"`?
A9. Are Zones 7 and 8 in the correct corners (source LEFT, page RIGHT — never swapped)?
A10. Does the eye-flow read in order: Chapter → Wordmark → Headline → Subtitle → Body → 시사점 → Source → Page?
A11. Is **Korean text in the correct register per zone** (Rule 7)? **Zone 3 headline · Zone 5 body bullets / table cells / card body / KPI captions · Zone 6 시사점 band — all 개조식**, ending in nouns or `-함 / -됨 / -임`, NOT in `-합니다 / -됩니다 / -이다 / -한다 / -다`. **Zone 4 subtitle is the ONLY full-sentence zone**, ending in `-합니다 / -됩니다 / -입니다`. Sibling bullets share parallel grammatical endings.

### B. Global rules

1. Is `pres.layout = "LAYOUT_WIDE"` set (13.333" × 7.5")? Never `LAYOUT_16x9`.
2. Is the dual `SNUBH 분당서울대학교병원` wordmark present on EVERY slide in the top-right corner (single rich-text run, not two `addText` calls)?
3. Is `SNUBH` at 11pt SemiBold and `분당서울대학교병원` at 10pt SemiBold (~91% smaller)?
4. Is the wordmark color `vision-blue` (`0047BA`) on light canvas and `on-dark` (`FFFFFF`) on Deep Navy / photo covers?
5. Is every text element using `fontFace: "Pretendard"`, `"Pretendard SemiBold"`, or `"Pretendard Medium"` — and nothing else?
6. Is the cover hero (60pt) the ONLY place `bold: true` is invoked? Are all other headlines using `fontFace: "Pretendard SemiBold"` instead?
7. Are content section heads rendered as `"N. {label}"` in 20pt SemiBold `vision-blue`?
8. Is body copy at `lineSpacingMultiple: 1.40` (NOT 1.55)?
9. Are multi-line Korean display headlines using `lineSpacingMultiple` between 1.05 and 1.10?
10. Is `charSpacing` capped at `-1` for Korean-dominant titles (never `-2` or below)?
11. Is the largest Korean multi-line content title size ≤ 40pt? Is the cover hero ≤ 60pt?
12. Are ALL buttons at `rectRadius: 0.08` (8pt rectangle), never pills?
13. Are palette swatches and hero bands at `rectRadius: 0` (hard corners)?
14. Are pills (`rectRadius: 0.20`+) used ONLY on status badges and pill tabs?
15. Is the page number positioned at bottom-RIGHT (`x: 12.30, y: 7.05`), never bottom-left?
16. Is the source line positioned at bottom-LEFT (`x: 0.38, y: 7.05`), italic, in `steel`, and **vertically aligned with the page number** (Zone 7 and Zone 8 share the same y)?
17. Is at most ONE photo-cover used in the deck? Are additional "moment" slides using solid `vision-navy`?
18. Is Royal Blue (`0047BA`) the dominant brand accent — never substituted by sky tints (`48A1E1`, `8ABCE7`)?
19. Is Deep Navy (`001F63`) the dominant hero surface — never substituted by sky tints?
20. Is the cover sky-blue accent rule (0.67"×0.04" at `y: 4.24`) present on every photo or navy cover?
21. Are alternating table rows using `canvas` and `sky-ice` fills with hairline horizontal dividers (no vertical dividers)?
22. Is the bottom strip (`y ≥ 7.05`) free of content cards — reserved for the source line and page number, both sharing `y: 7.05`?
23. Is no Notion purple (`6940B7`) present anywhere in the deck?

Run `extract-text` and visual QA via the standard PPTX skill workflow.

## Iteration Guide

1. Focus on ONE slide at a time. Reference component names and tokens directly (`{vision-blue}`, `{button-primary}`, `{rectRadius: 0.08}`) — do not paraphrase.
2. New CTAs default to `rectRadius: 0.08` (8pt rectangle); new content cards default to `rectRadius: 0.12` (12pt); palette swatches and hero bands stay flat at `rectRadius: 0`.
3. Default body to Body MD (14pt / Pretendard Regular / `lineSpacingMultiple: 1.40`); reach for Cover Hero (60pt Bold) strictly for the title-slide hero.
4. The cover is the only place `bold: true` appears. Every other headline uses `fontFace: "Pretendard SemiBold"`.
5. Royal Blue (`0047BA`) and Deep Navy (`001F63`) are the brand pair — keep them dominant. Sky tints are accents only.
6. Numbered section heads (`"N. {label}"` in 20pt SemiBold `vision-blue`) are the template's signature content-head pattern. Use them whenever a slide carries a numbered point in a sequence.
7. When introducing a new component, ask whether it can be expressed with the existing 8pt-rectangle button + 12pt-card + Royal Blue / Deep Navy / sky-tint vocabulary before adding new tokens.
8. The official "메인 컬러" palette slide is a reference, not decoration — render the swatches with hard corners (`rectRadius: 0`), in the exact palette order (`0047BA` → `48A1E1` → `8ABCE7` → `001F63`), at the documented y-position (`y: 3.25`).

## Known Gaps

- **Photography library** — the official template ships with a curated set of clinical/architectural photos for the cover. This skill does NOT bundle photo assets; the user must supply `imagePath` to `addCoverPhoto`. If no photo is supplied, fall back to `addCoverNavy` (the solid Deep Navy variant).
- **Animation/transition timings** are out of scope. PowerPoint transitions should be "no transition" or "fade only," never decorative slide transitions.
- **Inferred tokens** — `surface-soft` (`F4F7FB`), `hairline` (`D6E3EE`), `slate` (`4B5563`), `steel` (`6B7280`), and `on-dark-muted` (`B7CDE5`) are derived from sibling-skill conventions and were not directly observed in the official template's slide XML. Verify against any future template revisions; prefer the tokens documented in the template if they conflict.
- **Dark mode beyond the navy hero** is not surfaced — keep dark slides reserved for cover, chapter dividers, and closing moments only. Bulk content lives on white canvas.
- **Charts** — the official template includes embedded chart files (`ppt/charts/`) but this skill does not codify chart styling beyond color palette guidance. When charts are needed, apply `vision-blue` for primary series, `sky-mid` for secondary, `sky-light` for tertiary, and use the same `lineSpacingMultiple: 1.40` body rules for axis labels.
- **Photographic cover composition rules** (where to place the eyebrow/hero relative to focal points in the photo) are out of scope. The skill assumes the supplied photo has its visual focal point on the right half so the left-anchored eyebrow + hero stack reads cleanly. If the focal point is on the left, the user must crop/flip the photo before passing it to `addCoverPhoto`.
