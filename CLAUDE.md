# PPTX Agent Builder — Specification

## §1 Overview

A CLI tool that uses the Anthropic API to generate structured JSON content for a PowerPoint presentation, then renders that content into a polished `.pptx` file using python-pptx. Each slide maps to one of 11 archetypes (§2). Six curated colour palettes (§3) control all visual theming. The JSON schema (§5) is the single source of truth between the LLM and the renderer.

---

## §2 Slide Archetypes

Each archetype letter maps to a distinct visual layout rendered by `shapes.py`.

| Letter | Name            | Purpose                                              | Key Shapes                                          |
|--------|-----------------|------------------------------------------------------|-----------------------------------------------------|
| A      | COVER           | Title slide — first impression                       | Large title, subtitle, decorative hexagons in corners, full-bleed accent bar |
| B      | STATEMENT       | Bold single-stat or provocative claim                | Oversized number in rounded rectangle, diagonal accent strip, body text below |
| C      | THREE_COLUMN    | Three parallel points or pillars                     | Three rounded rectangles side-by-side, header ovals, icon placeholder lines |
| D      | CHART           | Data visualisation                                   | Title bar, large chart (bar/pie auto-selected by data shape), legend box |
| E      | TIMELINE        | Chronological or step sequence                       | Horizontal line of ovals connected by lines, step labels below each node |
| F      | QUOTE           | Pull quote or highlight insight                      | Giant quotation marks (text), centred quote text box, speaker attribution oval |
| G      | COMPARISON      | Two-option or before/after contrast                  | Two equal half-panels with contrasting palette fills, header ovals per side |
| H      | PROCESS         | Linear workflow                                      | Rounded rectangles as steps connected by chevron arrows, step numbers in ovals |
| I      | DATA_MOSAIC     | Mix of KPI tiles and a supporting visual             | 2–3 hexagon KPI tiles, freeform diagonal divider, supporting text column |
| J      | CALLOUT         | Single focused insight with emphasis                 | Large HEXAGON centred with key word, surrounding text bullets, accent border |
| K      | CLOSING         | Final slide / call-to-action                         | CTA text in rounded rectangle, contact line, decorative ovals, thank-you header |

### Archetype Rules
- No two **consecutive** slides may share the same archetype letter.
- Slide 1 must always be **A (COVER)**.
- Slide N (last) must always be **K (CLOSING)**.
- Archetypes B–J may repeat non-consecutively.

---

## §3 Colour Palettes

Six named palettes. Each defines `primary`, `secondary`, `accent`, `background`, and `text` as hex strings (no `#` prefix).

### 3.1 Ocean
Clean blues — technology, water, clarity.

| Role       | Hex      |
|------------|----------|
| primary    | 1A4F6E   |
| secondary  | 2E86AB   |
| accent     | A8DADC   |
| background | F0F7FA   |
| text       | 1C2B36   |

### 3.2 Earth
Warm browns and ochres — agriculture, land, sustainability.

| Role       | Hex      |
|------------|----------|
| primary    | 5C3D1E   |
| secondary  | A0522D   |
| accent     | D4A373   |
| background | FDF6EC   |
| text       | 2C1810   |

### 3.3 Forest
Deep greens — environment, growth, nature.

| Role       | Hex      |
|------------|----------|
| primary    | 1B4332   |
| secondary  | 2D6A4F   |
| accent     | 74C69D   |
| background | F0FAF4   |
| text       | 0D1F17   |

### 3.4 Sunset
Oranges and corals — energy, urgency, transformation.

| Role       | Hex      |
|------------|----------|
| primary    | 9E2A2B   |
| secondary  | E07A5F   |
| accent     | F2CC8F   |
| background | FEF9F0   |
| text       | 2C0A0A   |

### 3.5 Midnight
Dark navy and violet — authority, data, premium.

| Role       | Hex      |
|------------|----------|
| primary    | 0D1B2A   |
| secondary  | 1B2A4A   |
| accent     | 5BC0EB   |
| background | E8ECF1   |
| text       | 0D1B2A   |

### 3.6 Savanna
Warm yellows, khaki, rust — Africa, land, culture.

| Role       | Hex      |
|------------|----------|
| primary    | 7B4F2E   |
| secondary  | C17F3A   |
| accent     | E9C46A   |
| background | FDF8EE   |
| text       | 2E1503   |

### Palette Auto-Match Keywords

| Palette  | Topic keywords (case-insensitive)                                         |
|----------|---------------------------------------------------------------------------|
| Ocean    | water, ocean, sea, climate, fish, fisheries, blue, marine, coastal         |
| Earth    | agriculture, farm, land, soil, crop, food, meat, livestock, protein       |
| Forest   | forest, green, nature, environment, biodiversity, tree, carbon             |
| Sunset   | energy, fire, transformation, urgency, crisis, gap, imbalance             |
| Midnight | data, technology, digital, AI, cyber, finance, analytics                   |
| Savanna  | africa, senegal, sahel, savanna, west africa, pastoral, traditional        |

---

## §4 Typography & Layout Constants

- Slide size: 25.4 cm × 14.29 cm (widescreen 16:9)
- Title font: Calibri Bold, 32–44 pt (archetype-dependent)
- Body font: Calibri, 16–20 pt
- Caption/label font: Calibri, 11–13 pt
- Minimum contrast ratio: 4.5 : 1 (WCAG AA)
- Safe zone margins: 1.2 cm on all sides
- Shape corner radius (where applicable): 0.3 cm

---

## §5 JSON Content Schema

The LLM must output **only** valid JSON matching this schema. No markdown fences, no prose.

```json
{
  "topic": "<string>",
  "palette": "<one of: ocean | earth | forest | sunset | midnight | savanna>",
  "slides": [
    {
      "index": 1,
      "archetype": "A",
      "title": "<string, ≤ 60 chars>",
      "subtitle": "<string, ≤ 120 chars | null>",
      "body": "<string, ≤ 300 chars | null>",
      "bullets": ["<string ≤ 80 chars>"],
      "stat": {
        "value": "<string e.g. '43 %'>",
        "label": "<string ≤ 60 chars>"
      },
      "quote": {
        "text": "<string ≤ 200 chars>",
        "attribution": "<string ≤ 80 chars>"
      },
      "chart": {
        "type": "<bar | pie | line>",
        "title": "<string>",
        "labels": ["<string>"],
        "values": [0.0]
      },
      "columns": [
        {
          "heading": "<string ≤ 40 chars>",
          "body": "<string ≤ 120 chars>"
        }
      ],
      "timeline": [
        {
          "label": "<string ≤ 30 chars>",
          "description": "<string ≤ 80 chars>"
        }
      ],
      "steps": [
        {
          "label": "<string ≤ 30 chars>",
          "description": "<string ≤ 80 chars>"
        }
      ],
      "kpis": [
        {
          "value": "<string>",
          "label": "<string ≤ 40 chars>"
        }
      ],
      "left": {
        "heading": "<string ≤ 40 chars>",
        "bullets": ["<string ≤ 80 chars>"]
      },
      "right": {
        "heading": "<string ≤ 40 chars>",
        "bullets": ["<string ≤ 80 chars>"]
      },
      "cta": "<string ≤ 120 chars | null>",
      "speaker_notes": "<string | null>"
    }
  ]
}
```

### Schema Rules
- Every slide object must have `index`, `archetype`, and `title`.
- Only populate fields relevant to the archetype (others may be omitted or null).
- `bullets` arrays: 3–5 items for C/G/J/K archetypes; omit for others.
- `chart` is required for archetype D; omit for others.
- `stat` is required for archetype B; omit for others.
- `quote` / `attribution` is required for archetype F; omit for others.
- `columns` (3 items) required for archetype C.
- `timeline` (3–5 items) required for archetype E.
- `steps` (3–5 items) required for archetype H.
- `kpis` (2–3 items) required for archetype I.
- `left` + `right` required for archetype G.
- `cta` required for archetype K.

---

## §6 CLI Usage

```
python generate_pptx.py "Your topic here" [--palette ocean|earth|forest|sunset|midnight|savanna] [--slides N]
```

Output saved to `output/<slugified-topic>.pptx`.

Default slide count: 10 (minimum 6, maximum 15).
