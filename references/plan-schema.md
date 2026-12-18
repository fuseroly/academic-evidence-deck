# Plan schema for `forge.py build`

`plan.json` is a UTF-8 JSON object. Only `slides` is structurally mandatory; the fields below
make the talk defensible, readable and contract-ready. Unknown extra keys are preserved in the
plan but only documented keys affect rendering. Values in `<...>` are placeholders.

## Top level

| Field | Type | Purpose / rules |
|---|---|---|
| `schema_version` | string | Use `"1.0"`. |
| `case_id` | string | Copy verbatim from `/input/case.json`. |
| `deck_title` | string | Claim-style or accurate topic title. Used in reports. |
| `audience` | string | Who hears the talk; drives amount of background and terminology. |
| `language` | string | BCP-47-ish code (`en`, `zh-CN`, …). All visible text/notes should match actual task language. |
| `duration_minutes` | number | Total talk time. Every slide should carry `seconds`; sum = duration × 60. |
| `template` | path | Optional if `--template` supplied. Relative paths resolve from plan dir, input dir, work dir, cwd. |
| `constraints` | object | Optional `{ "slide_count": N, "duration_minutes": M }`; checked by `build`. Prefer also passing CLI `--expected-slides/--expected-minutes --strict-time`. |
| `sources` | array | Registry: `{ "id": "paper", "path": "paper.pdf", "title": "...", "sha256": "..." }`. `check-evidence` maps evidence `source` ids through this list. |
| `slides` | array | Nonempty ordered slide plans (alias `pages` accepted). Order = final speaking order. |
| `footer` | string | Optional default footer; per-slide `footer` overrides. |
| `takeaway_label` | string | Optional default label for callouts (e.g. `"Take-home"`). If omitted, text is shown alone. |

Asset paths may be absolute or relative to plan dir, input dir, work dir, template dir or cwd.
Use actual file names from `case_brief.json`; never assume `template.pptx` exists.

## Slide object (shared with `add_slide` operation)

### Identity, role, timing, notes

| Field | Type | Notes |
|---|---|---|
| `role` | string | `title/cover`, `question`, `gap`, `approach`, `method`, `result`, `comparison`, `mechanism`, `limitation`, `conclusion`, `summary`, `section/divider`, `closing/thankyou`, `references`. Role guides layout choice and report mapping. |
| `title` | string | Required for content; for `title` role first slide may use `deck_title`. Phrase as a defensible claim. Keep short enough for template title placeholder; long titles auto-reduce modestly then wrap. |
| `claim` | string | Optional explicit claim if different from title. Build report/evidence map falls back to title. |
| `audience_question` | string | Optional question this slide answers; copied into reports. |
| `seconds` | number | Planned speaking seconds. Sum must equal duration×60 when timing is enforced. |
| `notes` / `speaker_notes` / `narration` | string, list, or object | Prefer object keys: `opening`, `transition`, `emphasis`, `evidence`, `limitations`, `backup`, `question`, `audience_takeaway`. `format_notes` renders labels + text. Every slide should have notes. |
| `evidence` | array | Structured page evidence; see below. |
| `sources` | array | Optional human-readable source labels for this page. |
| `source_line` / `source_label` | string | Visible source/figure locator used by visual captions if `visual.source` absent. |
| `uncertainty` / `limitations` | string/list | Copied to evidence map and should be spoken/written in notes where relevant. |
| `footer` | string | Slide footer text. |
| `layout` | string or int | Optional explicit layout name or 0-based `global_index` from `inspect`. Auto-selected when omitted. |
| `layout_mode` | string | `"custom"` to force composed body instead of body placeholder; default automatic. |
| `body_box_in` | array | Optional override `[left,top,width,height]` inches for custom body content. |
| `space_after_pt`, `line_spacing`, `takeaway_label` | number/string | Optional typography tweaks. |

For `role: "title"`: put `subtitle`/`tagline`, plus optional `author`/`authors`, `presenter`,
`affiliation`, `organization`, `date`, `contact`, `meta_lines`. `bullets/body` may add short
metadata lines. For `section`/`closing`: `subtitle`, `takeaway`, or short bullets.

### Standard text content

- `bullets`: list of strings or paragraph objects. Each object:
  `{ "text": "...", "level": 0, "size": 20, "bold": false, "italic": false, "color": "text|muted|accent1|#RRGGBB", "bullet": true/false, "space_after": 8 }`.
  `level` indents nested points. On template body placeholders, paragraph/bullet style is
  inherited from the template; on custom text boxes a bullet glyph is added.
- `body` / `paragraphs`: alias accepted wherever `bullets` is; a string splits into paragraphs.
- `takeaway`: short one-sentence implication; rendered as a subtle accent-tinted callout at the
  bottom of the body area and reduces remaining body height. Keep it distinct from the title.
- `quote` + `quote_attribution`: for a quote/statement-only slide (no visual): large italic
  centered quote with accent rule. Can also be `visual: {"type":"statement","text":"...","attribution":"..."}`.

If the slide has only bullets and no visual/blocks, `build` fills the template's body
placeholder. With a visual/block, it composes columns natively in the template's body region
and removes unused body placeholders.

### `visual` object

Exactly one of:

1. **Image** `{"type":"image","path":"assets/fig2.png","caption":"...","source":"Fig. 2b, p. 5","alt":"...","caption_size":11.5}`
   - `path` required. `caption` and `source` combine into a visible caption below. `alt` defaults
     to caption/path; always provide meaningful alt text for scientific images.
   - Contain-fit inside its box; native aspect ratio preserved; centered; no crop/distortion.
2. **Panels** `{"type":"panels","panels":[{"path":"a.png","label":"a","caption":"..."},...],"caption":"..."}`
   - Up to 3 columns (`n=2` → 2 cols, `n=3` → 3, `n=4` → 2×2, etc.). Each panel gets its own
     contain-fit image + small caption. Put source locator in panel captions if no overall line.
3. **Table** `{"type":"table","rows":[["Header","A"],["Row","1.2"]],"header":true,"col_widths":[1.4,1.0],"caption":"...","source":"Table 1, p. 4","font_size":14,"first_col_bold":true,"align_numeric":true}`
   - Rows are strings/values converted to text. Header row uses template accent fill. Native
     editable table, auto font sizing based on grid size (floor ~10.5 pt), right-aligned numeric
     cells. Keep ≤6–8 rows and ≤5–6 columns on one slide. Put exact decimal values as strings if
     formatting matters.
4. **Chart** `{"type":"chart","chart_type":"column","title":"...","categories":["A","B"],"series":[{"name":"Yield (%)","values":[58,64]}],"x_title":"Catalyst","y_title":"Yield (%)","data_labels":true,"number_format":"0","legend":false,"gridlines":true,"caption":"...","source":"...","y_min":0,"y_max":100,"gap_width":65}`
   - Native editable chart with embedded workbook. `chart_type`: `column`, `bar`, `line`, `area`,
     `pie`, `doughnut`, `radar`, `scatter`/`xy`, `scatter_lines`, `stacked_column`, `stacked_bar`,
     `percent_stacked_column`, `percent_stacked_bar`.
   - Category charts need `categories` and every series `values` same length. Scatter series:
     `{name, x_values:[...], y_values:[...]}` or `{name, points:[{x,y},...]}`.
   - `series` may be list of `{name,values}`; a single list of numbers also accepted.
   - Charts default: legend shown when >1 series, data labels off, value major gridlines on,
     `number_format` used for axes/data labels if supplied. Non-negative bar/column/area start
     at zero automatically. Override `y_min/y_max` only for a defensible reason; negative data
     with explicit `y_min` is honored. For error bars/annotations Python-pptx cannot bind, keep
     the original sourced image instead.
5. **KPI cards** `{"type":"kpi","items":[{"value":"64%","label":"Yield","detail":"n = 3"},...],"caption":"..."}`
   - 2–4 cards recommended (layout supports up to 8 in rows); large accent value, label, small
     detail. Native editable shapes/text. Values must be taken directly from source.

`visual.type` aliases `bar/column/line/...` treated as chart type if no `chart_type` given.
`figure` is accepted as an alias of `visual`. `format_notes` ignores empty notes.

### `two_columns` (alias `columns`)

List of 2–3 objects:

```json
{"heading":"Catalyst A","bullets":["Yield: 58%","n = 3"]}
```

Each becomes a subtle template-tinted card with accent rule; heading 18–20 pt accent,
body auto-fit 13–20 pt. Column may instead provide `body`/`paragraphs`/`text`; optional
`image`/`path` plus `caption` places a contain-fit picture in the top half. Use for contrasts,
two-arm designs, before/after, mechanism vs observation. Not for long paragraphs.

### `kpi` (top-level alias)

Equivalent to `visual: {"type":"kpi","items":[...]}`; accepts list or object with `items`.

### `elements` — precise custom native composition

When templates or requested visuals are not covered by components, `elements` is a list of
objects rendered in order inside a custom-body slide. Each uses `box_in:[left,top,width,height]`
in inches or `x/y/w/h`. Coordinates are absolute slide inches (origin top-left). Common keys:
`type`, `name`, `fill`, `line`/`outline`, `color`, `rounded`, `padding`, `align`, `anchor`,
`bullet_default`, `font_size`, `bold`, `heading`, `heading_size`, `accent_bar`.
Colors accept palette names or hex.

| `type` | Fields / behavior |
|---|---|
| `text` / `textbox` | `text` or `paragraphs`/`bullets`; optional background `fill` + `outline`; auto-fit size when no explicit run sizes. |
| `rect` / `shape` | `fill` (default accent), optional `line`, `rounded`, `shape`: `rect`, `oval`, `arrow`, `chevron`, `triangle`, `rounded_rect` (via rounded). |
| `card` / `panel` / `callout` | Rounded tinted card, optional `heading`, `paragraphs`/`bullets`/`body`/`text`, `accent_bar` (default true), `accent_color`, `fill`, `line`, `padding`. Great for timelines/pipeline boxes/limitations callouts. |
| `image` | `path`, `caption`, `alt`, `caption_size`; contain-fit. |
| `table` | `rows`, `header`, `col_widths`, `caption`, `font_size`. |
| `chart` | Same keys as chart visual. |
| `kpi` / `metrics` | `items` or `metrics`. |

Example timeline (native): background line `rect` at y=3.5 in, then three `card` elements across
the body with headings "Question", "Evidence", "Limitation", and one `arrow`/chevron between.
Avoid overlapping text boxes; compute coordinates from the actual canvas/template inventory.

## `evidence` entry

```json
{"source":"paper","page":3,"pdf_page":3,"slide":null,"locator":"Fig. 2b, p. 3; Results ¶2",
 "quote":"verbatim short passage from the paper","value":"64%","note":"optional context"}
```

- `source` may be a source id from top-level `sources` or a filename/relative path in
  `case_brief.json`; `source_path`/`path` explicitly names the file.
- `quote`/`verbatim`/`text`/`excerpt` and `value`/`values`/`stat` are checked against extracted
  page-scoped text by `check-evidence`. A page-scoped quote must occur on that page if page
  markers exist. `value` may be a string or list of exact short values. Ranges/units must be
  written as they appear in the source (e.g. `12.4 ± 0.3 mM`, not rounded by memory).
- `check-evidence` counts entries as verified (exact normalized quote/value), partial (punctuation/
  spacing-fold match or page-only), unverified (not found/extraction issue), missing (slide has
  no entries). Not found never proves the paper lacks it—check the actual page/OCR.

## Native chart/table/image decision guide

| Evidence available | Use |
|---|---|
| Explicit numbers in text/table/data file, no complex error marks | Native chart (`chart`) for editability |
| Numeric table only | Native `table`; optionally native chart from same numbers |
| Raster figure with axes/curves/data not tabulated | `image` (or `panels`) only; caption + locator; no digitization |
| Error bars, significance brackets, unusual glyph annotation needed | Keep original sourced image; disclose not redrawn |
| Multiple panels a/b/c | `panels` with labels/captions; preserve each aspect |
| Single decisive number + qualifier | `kpi` cards (values exact, e.g. include ±/n if source gives) |

## Design defaults (template wins where it specifies)

- Body text defaults scale 24→14 pt by density; title ~30 pt on widescreen, 27 pt on 4:3.
  Default-script fonts/placeholders inherit template typeface/colour; added elements use theme
  fonts and accent palette.
- Accent tint cards, takeaway strip, table header/rows, KPI cards derive from template theme
  accent1/2 etc. Theme XML is never rewritten.
- Body area is measured from the chosen layout's body placeholder (or derived below title if
  none). All content is kept inside slide bounds; captions reserve their own height so images
  aren't clipped by captions.
- One idea per slide; leave empty space rather than shrinking to unreadable size. If evidence
  needs more room, split the slide (within fixed count) or move supporting detail to notes.

