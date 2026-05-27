# Hudson Yards Office Perspectives — Slide Generator

A single-purpose Python script that builds a JLL-style "Hudson Yards Office Perspectives" research slide from three data files in `data/`. Drop in fresh CSVs and JSON each quarter, run the script, get a refreshed `.pptx`.

---

## Project structure

```
hudson-yards-deck/
├── generate_slide.py            # the entire build script (python-pptx)
├── data/
│   ├── vacancy_trends.csv       # quarterly Direct / Sublet / Overall %
│   ├── summary_stats.json       # totals + end-of-line labels
│   └── large_block_availabilities.csv   # right-side table rows
├── hudson_yards.pptx            # earlier output (kept for diff)
└── hudson_yards_v2.pptx         # current output of generate_slide.py
```

---

## Workflow

```mermaid
flowchart LR
    subgraph Inputs["data/ folder"]
        T["vacancy_trends.csv<br/>29 quarters<br/>Q1 2019 to Q1 2026"]
        S["summary_stats.json<br/>totals_sf, end_of_line_pct,<br/>as_of_quarter"]
        A["large_block_availabilities.csv<br/>10 building rows"]
    end

    subgraph Loaders["generate_slide.py loaders"]
        LT["load_trends<br/>divides by 100"]
        LS["load_stats<br/>raw JSON dict"]
        LA["load_availabilities<br/>unescapes newlines"]
    end

    subgraph Build["Slide composition (python-pptx)"]
        H["Header + Title + Subtitle"]
        SS["Summary strip<br/>Direct / Sublet / Overall totals"]
        LC["Line chart<br/>Direct, Sublet, dashed Overall<br/>plus end-of-line percent labels"]
        RT["Right table<br/>Hudson Yards Large<br/>Block Availabilities"]
        F["Footer: Source, page, copyright"]
    end

    Out["hudson_yards_v2.pptx<br/>16:9 single slide"]

    T --> LT --> LC
    S --> LS --> SS
    S --> LC
    A --> LA --> RT
    LS --> H
    H --> SS
    SS --> LC
    LC --> RT
    RT --> F
    F --> Out

    classDef input fill:#e9cede,stroke:#b11b1b,color:#1f1f1f
    classDef load fill:#bed9e7,stroke:#2c556e,color:#1f1f1f
    classDef build fill:#f2f2f2,stroke:#2f2f2f,color:#1f1f1f
    classDef out fill:#2a2a2a,stroke:#1f1f1f,color:#ffffff
    class T,S,A input
    class LT,LS,LA load
    class H,SS,LC,RT,F build
    class Out out
```

---

## Inputs — `data/`

### 1. `data/vacancy_trends.csv`

Quarterly Trophy-class vacancy rates. **Must contain exactly 29 rows** (the script raises `ValueError` otherwise — see [generate_slide.py](generate_slide.py#L42-L45)).

| Column | Type | Notes |
|---|---|---|
| `quarter` | string | `Q1 2019` … `Q1 2026` — drives x-axis categories |
| `direct` | number | Percent as number (e.g. `1.5` = 1.5%) |
| `sublet` | number | Percent as number |
| `overall` | number | Percent as number (rendered as dashed black line) |

> **Loader behavior**: [`load_trends()`](generate_slide.py#L31-L51) divides every percent by 100 so values become decimals (`1.5 → 0.015`). The chart's value axis uses Excel `0%` format which multiplies back by 100. Don't pre-divide in the CSV.

Sample (first 4 rows):

```csv
quarter,direct,sublet,overall
Q1 2019,1.5,0.6,2.1
Q2 2019,1.6,0.7,2.3
Q3 2019,1.8,0.8,2.6
Q4 2019,2.0,0.9,2.9
```

---

### 2. `data/summary_stats.json`

Drives the summary strip above the chart **and** the colored end-of-line `%` callouts on the chart. Must stay in sync with the last row of `vacancy_trends.csv`.

```json
{
  "as_of_quarter": "Q1 2026",
  "totals_sf": {
    "direct":  489950,
    "sublet":  244840,
    "overall": 734790
  },
  "end_of_line_pct": {
    "direct": 2.3,
    "sublet": 1.1,
    "overall": 3.4
  }
}
```

| Field | Used for |
|---|---|
| `as_of_quarter` | Label above summary strip: *"Total Q1 2026 Trophy vacancy by lease type (s.f.)"* |
| `totals_sf.{direct,sublet,overall}` | The three big numbers in the summary strip (formatted with thousands separators) |
| `end_of_line_pct.{direct,sublet,overall}` | The colored labels at the right end of each line in the chart |

> ⚠ `end_of_line_pct` values are written as percent numbers (`2.3` not `0.023`) — they're appended with a literal `%` sign.

---

### 3. `data/large_block_availabilities.csv`

Populates the right-side table. **Exactly 10 rows** are expected by the current layout (row heights are pinned in [generate_slide.py](generate_slide.py#L367-L369)).

| Column | Type | Notes |
|---|---|---|
| `address` | string | Left-aligned in the table |
| `property_class` | string | `Trophy`, `A`, etc. |
| `space_type` | string | `Direct` or `Sublet` |
| `total_contiguous_sf` | integer | Rendered with thousands separators |
| `space_information` | string | Multi-line cells use literal `\n` in the CSV (e.g. `Dentsu Group;\nFloors 6-10`); the loader unescapes them to real newlines |

Sample (first 3 rows):

```csv
address,property_class,space_type,total_contiguous_sf,space_information
70 Hudson Yards,Trophy,Direct,280125,Floors 38-45
341 9th Ave,A,Sublet,322260,Dentsu Group;\nFloors 6-10
341 9th Ave,A,Direct,309258,Floors 5-6
```

---

## Output — `hudson_yards_v2.pptx`

A single 16:9 widescreen slide (13.333" × 7.5"). Layout:

```
┌─────────────────────────────────────────────────────────────────────────┐
│ Hudson Yards Office Perspectives                                        │  ← red header label
│ Trophy vacancy declines further given the lack of newly built space     │  ← title
│ Existing large blocks are heavily concentrated in older, renovated …    │  ← italic subtitle
│                                                                         │
│ ┌── Total Q1 2026 Trophy vacancy ──┐  ┌── Hudson Yards Large Block ───┐ │
│ │ Direct │ Sublet │   Overall      │  │      Availabilities           │ │
│ │489,950 │244,840 │   734,790      │  ├───────────────────────────────┤ │
│ └──────────────────────────────────┘  │ Address │ Class │ Type │ SF…  │ │
│                                       │ 70 Hudson Yards  Trophy …     │ │
│ ┌──── Trophy vacancy rate chart ───┐  │ 341 9th Ave      A       …    │ │
│ │ 20% ┤                            │  │ … 10 rows alternating fill    │ │
│ │     │       ╭─ Direct (pink)     │  │                               │ │
│ │     │      ╱╲                    │  │                               │ │
│ │     │     ╱  ╲    Sublet (teal)  │  │                               │ │
│ │     │    ╱    ╲ ╭───── Overall   │  │                               │ │
│ │  0% ┤___╱______╲╯___ (dashed)    │  │                               │ │
│ │     2019  …  2022  …  Q1 2026 3.4%  │                               │ │
│ │                            2.3%  │  │                               │ │
│ │                            1.1%  │  │                               │ │
│ └──────────────────────────────────┘  └───────────────────────────────┘ │
│                                                                         │
│ Source: JLL Research              9                © JONES LANG …  2026 │  ← footer
└─────────────────────────────────────────────────────────────────────────┘
```

### Visual elements (and where they're built)

| Element | Source data | Code |
|---|---|---|
| Red "Hudson Yards Office Perspectives" header | hardcoded | [L116-L118](generate_slide.py#L116-L118) |
| Title + italic subtitle | hardcoded | [L121-L127](generate_slide.py#L121-L127) |
| Summary strip ("Total Q1 2026 …") | `summary_stats.json` | [L138-L189](generate_slide.py#L138-L189) |
| Line chart (Direct / Sublet / Overall) | `vacancy_trends.csv` | [L194-L260](generate_slide.py#L194-L260) |
| End-of-line % callouts | `summary_stats.json` → `end_of_line_pct` | [L210-L255](generate_slide.py#L210-L255) |
| Y-axis 0–20%, 2% gridlines | hardcoded | [L262-L267](generate_slide.py#L262-L267) |
| Right-side data table + blue title bar | `large_block_availabilities.csv` | [L279-L369](generate_slide.py#L279-L369) |
| Footer (source, page, copyright) | hardcoded | [L372-L380](generate_slide.py#L372-L380) |

---

## How to run

Prerequisites:

```bash
pip install python-pptx lxml
```

Then from the project root:

```bash
python generate_slide.py
```

This reads `data/*` and writes `hudson_yards_v2.pptx` to the project root. Open it with:

```bash
open hudson_yards_v2.pptx          # macOS — opens in Keynote or PowerPoint
```

---

## Refreshing for a new quarter

1. **Append the new quarter** to `data/vacancy_trends.csv` (still keep total at 29 rows — drop the oldest if you want a rolling window).
2. **Update `data/summary_stats.json`**:
   - `as_of_quarter` → new label (e.g. `"Q2 2026"`)
   - `totals_sf` → new aggregate square footage
   - `end_of_line_pct` → must equal the values in the new last row of `vacancy_trends.csv`
3. **Refresh** `data/large_block_availabilities.csv` with the current top-10 listings (keep exactly 10 rows).
4. Run `python generate_slide.py`.

---

## Known gotchas

The script encodes two non-obvious OOXML fixes for the line chart. Preserve these if you ever edit chart code:

- **`<c:dLbls>` ordering** — Per the CT_LineSer schema, `<c:dLbls>` must appear **before** `<c:cat>`, `<c:val>`, `<c:smooth>` inside `<c:ser>`. Appending it to the end silently breaks line rendering in Keynote and macOS PowerPoint. See the `_insert_in_ser` helper at [generate_slide.py L194-L201](generate_slide.py#L194-L201).
- **Sibling show-flags inside `<c:dLbls>`** — Per CT_DLbls, the sibling `c:showVal`/`c:showCatName`/`c:showSerName`/etc. flags **after** the `<c:dLbl>` children control the series-wide default. Without setting them all to `0`, every other data point falls back to PowerPoint's built-in default labels → a wall of overlapping text across the chart. See [generate_slide.py L242-L249](generate_slide.py#L242-L249).

---

## Color palette

Approximated from the JLL slide ([generate_slide.py L73-L86](generate_slide.py#L73-L86)):

| Token | Hex | Used for |
|---|---|---|
| `COLOR_HEADER_RED` | `#B11B1B` | Top header label |
| `COLOR_TITLE` | `#2F2F2F` | Title + body text |
| `COLOR_SUBTITLE` | `#4A4A4A` | Italic subtitle + footer |
| `COLOR_PINK` | `#D88AB6` | Direct line + summary strip cell |
| `COLOR_TEAL` | `#2E86AB` | Sublet line + summary strip cell |
| `COLOR_BLACK` | `#1F1F1F` | Overall (dashed) line |
| `COLOR_TABLE_HEADER` | `#2C556E` | Right table title bar + header row |
| `COLOR_TABLE_ALT` | `#F2F2F2` | Alternating table row fill |
