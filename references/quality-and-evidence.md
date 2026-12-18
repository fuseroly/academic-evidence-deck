# Academic evidence, template fidelity, and quality gates

Deck Forge automates the mechanical and structural parts of academic slide production. The
agent using it owns the scientific reading, narrative judgement, and final visual sign-off.
This reference defines the standards those decisions must meet and the limits of mechanical
verification.

## 1. Full-source and uncertainty rules

Academic slides fail most expensively through quiet distortion: a rounded number missing its
uncertainty, a caption detached from its figure, a significant-looking curve that was never in
the paper, or a bar chart with a truncated baseline. Apply these rules throughout:

1. **Source hierarchy**: actual supplied paper/data/figure/template/task text override memory,
   labels, metadata summaries, and a starting deck's stale claims. When the starting deck
   conflicts with the source paper, the task's revision instruction decides which value to
   place; record both before/after and evidence.
2. **Exact values**: copy numbers with their sign, significant figures/decimals, exponent,
   unit, uncertainty/interval, sample size and comparison condition when relevant. Never round
   by impression. If the paper writes `64% (n = 3)`, the slide should retain the qualifier if
   omitting it would change interpretation.
3. **Attribution**: every figure/table/claim points to a concrete source locator: figure/table
   number and page, section/paragraph, equation, or data file row/column. The locator on the
   slide and the one in evidence_map must agree.
4. **Figure identity**: preserve figure/table numbering and panel letters. If a raster image is
   the only evidence, insert that original image at native aspect ratio with caption/locator.
   Do not claim a hand-drawn or inferred chart is the paper's figure; do not extract values by
   eyeballing pixels. Resolve missing figure identity explicitly.
5. **Conditional claims**: keep population/sample, intervention, comparator, system/conditions
   and timepoint. Titles should not generalize beyond the design (e.g. small in-vitro result
   should not become a clinical claim).
6. **Uncertainty and limitations**: report what the material reports (or states is not reported),
   e.g. small n, no interval, narrow condition range, baseline differences, model assumptions,
   missing replication/controls. Turning "not reported" into "no effect" is forbidden.
7. **No invented novelty/priority**: avoid "first", "unprecedented", "proves", "best" unless
   the supplied material explicitly supports it with scope. Prefer calibrated verbs.
8. **Missing evidence is a finding about the evidence, not a fact about nature**: say
   "not reported in the supplied materials" rather than "does not exist".

### Evidence map (`evidence_map.json`)

`build` writes one record per slide:

- `slide` (1-based), `role`, `title`, `claim`, `audience_question`, `seconds`, layout/body mode;
- `evidence`: exact structured entries from the plan (source/page/locator/quote/value/note);
- `sources`, `source_line`, `uncertainty`, `notes_summary`, `visual`;
- top-level `case_id`, `deck_title`, audience/language/duration, sources registry, template
  record and `build_output_sha256`.

For edit mode, the plan-equivalent provenance lives in `edit_report.json` operations (target,
before/after, evidence, timestamp) plus `deck_diff.json`. If an adaptation needs a slide-level
map of kept pages, assemble one from final inventory + original evidence; never overwrite
historical diffs to make stale data appear current.

`check-evidence` compares quotes/values with `case_brief.json` extracted page text. Use it as a
typo/locator alarm, not as scientific validation:

- normalized whitespace exact quote / exact short value → `verified`;
- punctuation/spacing-fold only, or page exists without quote/value → `partial`;
- not found or source missing → `unverified`; no entry → `missing`.
- Scanned pages/math/superscript extraction can produce false negatives; inspect actual PDF
  render/OCR. Conversely string match does not prove context/claim correctness.

## 2. Narrative design: every page earns its place

Before writing slide JSON, draft the argument in prose/outline:

1. What question does the audience need answered?
2. Which 3–5 claims answer it, in what order?
3. What evidence does each claim need visible?
4. What caveat or boundary qualifies it?
5. What should the audience remember/do after that page?

### Assertion–evidence titles

- Prefer a claim title supported by the page: "Catalyst B raises yield by six percentage points"
  beats "Results" or "Catalyst comparison". The title should be natural to say aloud and fit
  one line in the template's title placeholder.
- Scope/hedge accurately: "Under condition C, B yields six points more than A" rather than
  universal "B is better".
- Do not use the title for a citation-only label or clickbait. If a question is unknown, title
  can be a focused question; do not pretend an answer.
- Read titles alone in sequence; they should form a coherent talk abstract.

### Page roles and sequence

| Role | Job | Typical visual form |
|---|---|---|
| `title` | Topic/claim + scope/audience context; authors/date if supplied | Template title/subtitle placeholders; no bullets |
| `question` / `gap` | Why audience should care; what is unknown | 2–4 short bullets or a large framing statement/quote |
| `approach` / `method` | Minimal design logic: system, data, intervention, measure, comparison | Simple two/three-column cards or native schematic; no wall of protocol prose |
| `result` | One quantitative/qualitative finding with visible evidence | Native chart/table/KPI or original sourced figure + caption/locator |
| `comparison` | Contrast two conditions/models/arms, clear basis | Two-column cards or compact native table |
| `mechanism` | Proposed explanation/pathway, labelled as such | Native card/arrow diagram from sourced components; don't draw unsupported detail |
| `limitation` | Honest caveat + direction/consequence | Short bullets/callout, not buried in tiny footer |
| `conclusion` / `summary` | 2–3 claims mapped to earlier pages | 3–4 bold takeaway cards/bullets |
| `section` | Signpost a new act (optional) | Template section layout with title/subtitle |
| `closing` | Thank you/questions + one-line takeaway or limitation | Title layout; no new evidence |
| `references` | Selected sources/resources if requested | Compact readable list/two columns |

Adapt to actual fixed slide count and duration. If time is tight, cut duplicate background and
move secondary detail to notes/backup rather than crowding slides. If mandatory pages exceed
time, follow task priority and record timing tension.

### Speaker notes

Notes are a spoken script scaffold, not a second slide body. Structured notes can carry:

- `opening`: attention/framing sentence;
- `transition`: bridge from previous/next page;
- `emphasis`: the one inference or number to stress;
- `evidence`: how the visible evidence supports the claim (read axes/condition);
- `limitations`: caveat or alternative explanation;
- `backup`: anticipated question/answer; `timing` if useful.

Avoid simply re-reading bullets. Write in the audience's language, use exact values, and keep
notes aligned with the current version after edits.

## 3. Visual system and template fidelity

**The actual template wins** over generic defaults. Inspect its masters/layouts/theme, aspect
ratio, typography, footer/slide-number treatment, margins and accent direction.

### Layout preservation

- `build` opens the actual template file as package root and removes only sample slides. It
  keeps masters/layouts/theme relationships intact; theme XML hash is recorded and audited.
- Ordinary claim+bullets pages fill real body placeholders (inheriting template bullet, font,
  colour and footer style). Custom/visual pages fill the title placeholder, measure the body
  placeholder's geometry, remove only unused placeholders, and add native content inside that
  body region with theme fonts/colours.
- Explicit `layout` overrides should be deliberate; verify placeholders and decorations on the
  rendered page. For multi-master templates, global layout indices come from `inspect`.
- Do not replace pages with full-slide images; every text/table/chart remains editable. Images
  are only for genuine image evidence.
- If no template is supplied, fallback scales default Office layouts to a true 16:9 canvas and
  uses the default Office theme. Record fallback in build_report; don't claim it used a template.
- Templates differ; never overwrite template theme/master/footer with Deck Forge defaults.
  Added elements derive palette/fonts from the inspected theme, but brand-specific decorative
  placeholders should stay as the template defines.

### Type and density defaults (widescreen; template overrides)

| Element | Default |
|---|---|
| Cover/section title | Template-inherited (often 40–44 pt); closing 22 pt subtitle for line |
| Slide claim title | ~30 pt (27 pt on 4:3) bold; reduce modestly for very long claims, never to sub-24 by builder |
| Bullets body | Auto-fit 24→14 pt using conservative box estimate; typical 18–24 pt, paragraph spacing ~8 pt, line spacing ~1.08 |
| Two-column body | 13–20 pt auto-fit, heading 18–20 pt bold accent |
| Takeaway strip | 13–16 pt semibold on accent tint with accent left bar |
| KPI value / label / detail | 27–40 pt accent (contrast-aware), ~16.5 pt bold label, ~12.5 pt muted detail |
| Table | ~15 pt for ≤4×4 down to ~12.5 pt dense; floor ~10.5 pt; header accent fill/ink, subtle row bands, numeric right-align |
| Chart | ~14.5 pt title, ~11.5 axis titles, ~10.5 tick/data labels; gridlines subtle; legend bottom only if >1 series |
| Captions/source | ~11.5 pt muted; include locator |
| Footer/page number | ~9.5 pt muted if template did not supply |

Limits: ≤3–6 bullets, roughly ≤12 words/bullet, body words ~35–60; table ideally ≤6×5; one
decisive visual occupying meaningful area (not decorative clip art). When the template's own
font size is smaller/larger, preserve its hierarchy rather than blindly overwriting. Added
content uses theme major/minor Latin/East-Asian fonts where known.

### Color, contrast, images, charts

- One accent family for emphasis, neutral dark text on light canvas; dark template background
  handled by template placeholders; added cards use tints/mixes of theme accent/background.
- Accent strip behind text uses `best_ink` choice based on relative luminance; KPI accent value
  falls back to dark text if accent contrast against tinted card is insufficient.
- Never encode meaning by colour alone: direct labels/legend/units present.
- Images contain-fit with native aspect ratio, centered; captions reserve space so pictures are
  not cropped by captions. Record pixel dimensions. Alt text describes scientific content.
- Charts:
  - native editable `chart` parts with embedded workbook updated by `update_chart`;
  - bar/column/area nonnegative values baseline at zero; axis titles and units explicit;
  - show data labels when few bars and exact values matter; pie/doughnut uses categorical palette
    from theme; line uses markers and no smoothing; scatter uses XY numeric x-axis;
  - no invented error bars/significance. If source requires them and existing chart lacks,
    keep original image or explicitly disclose limited chart.
- Tables: keep headers with units, enough precision, number alignment right by default;
  caption/source directly below; no arbitrary rounding.

## 4. Mechanical audit + mandatory human/agent review

`forge.py audit` writes `audit_report.json`:

**Hard defects (exit nonzero / finalize blocks complete):**

- deck unreadable/zero slides; content-bearing shape extends beyond canvas >0.03 in;
- explicit text below 8 pt; placeholder prompt text ("Click to add…", "Lorem ipsum", …) remains;
- picture distorted >5% relative to cropped native aspect; chart has no readable series;
- slide count ≠ plan/required count; render/evidence records stale or failed (when supplied);
- edit report scope failure; required completion prerequisites missing.

**Warnings requiring judgement/fix:**

- body text <12 pt, title estimated >2 lines, estimated text overflow >1.10× box height,
  dense text >700 chars, table >8×6 or estimated cell overflow, low-res picture <72 dpi at size;
- missing alt text, likely overlap >16% of smaller content box, missing speaker notes,
  content slide lacking title placeholder, missing page numbers on >1 slide, unresolved
  TODO/TBD/citation markers;
- plan/deck title mismatch, missing structured evidence/planned notes, timing incomplete or sum
  mismatch, evidence audit unverified/missing, non-zero bar/column axis auto-value, dense table,
  template theme/layout inventory mismatch.

Mechanical audit cannot see: wrong semantics hidden in fluent text, subtle source
misinterpretation, missing context not encoded in plan, low-contrast template decoration,
font substitution/glyph correctness, clipping caused by exact font metrics if estimator
underestimates, or aesthetics/narrative quality.

**Therefore final review must:**

1. Open `previews/contact_sheet.png` for rhythm/whitespace/consistency.
2. Open every `slide-NNN.png` at high resolution; specifically check title line count, last
   lines near box bottoms, bullet indents, symbols/sub/superscripts, caption/source legibility,
   chart tick labels/axis starting baseline/legend, table headers and wrapped cells, images
   and captions, footers/page numbers, placeholder/master styling.
3. Compare every displayed number/unit/figure/table/quote with the source page; verify notes.
4. Fix by shortening text, moving detail to notes, changing layout/components, or splitting
   pages—then rerender/reaudit. Do not lower font below floor or shrink margins to hide overflow.
5. Record residual limitations/unverified items honestly in result.

## 5. Edit quality: minimal change, maximum proof

- Freezing/reading baseline first prevents accidental rewriting. Use exact shape ids and old
  anchors; never "replace whole shape" because an anchor mismatch.
- One operation = one intention (e.g. change one number; update notes separately). Distinguish
  cosmetic layout (no evidence needed mechanically) from scientific value/figure identity
  (evidence required and recorded).
- Synchronize repeated numbers across title, bullets, table, chart, caption and notes. A page
  passes only if every occurrence agrees with the same source.
- After edit, run render and inspect the edited pages **and neighbours** because text growth/
  moved figures can collide with footer/captions on adjacent layout.
- Read `deck_diff.json`: unchanged slides should show status unchanged; changed slides list
  exact targets; any scope violation means fail/rollback. Whole-file hash changes from package
  save metadata are expected; per-part XML evidence is authoritative for minimal scope.
- Render baseline and candidate with the same backend/DPI and run `pixel-diff`: non-allowed
  slides should be pixel-identical, allowed slides should change only inside intended regions
  when regions are supplied, and notes-only edits should leave the whole deck pixel-identical.
  Review the changed pixels visually—the diff proves scope, not that the new content is correct.
- `font_record.json` records theme/literal fonts, embedded files and local availability. Treat
  missing/unverified fonts as warnings requiring glyph inspection in the actual previews, not as
  automatic render failures or automatic proof of substitution.

## 6. Innovation and verification claims (honest wording)

This skill's implementable contributions:

- **Assertion–evidence plan → native deck**: each slide carries role, claim, evidence, notes,
  timing; unresolved evidence can be machine-audited against extracted text.
- **Template-aware native composition**: reads actual masters/layouts/theme/placeholders and
  uses them; fills body placeholders for standard content, measures body geometry for richer
  native components (chart/table/image/panels/two-column/KPI/custom elements).
- **Guarded local editing + package-level scope proof**: rich-run-aware replacements,
  style-preserving cell edits, native chart embedded-workbook data updates, aspect-preserving
  image swaps; numeric/scientific changes blocked without evidence; diff compares slide XML,
  notes, chart parts and shape inventory; immutable snapshot history + rollback.
- **Reality-bound export record**: actual Office backend execution, PDF/PNG page-count checks,
  pixel variance, input/output hashes, backend/version/attempt logs; audit refuses stale preview.
- **Rendered scope + font provenance**: baseline-vs-candidate pixel comparison with per-slide and
  allowed-region enforcement, plus hash-bound font/embedded-font availability record; both feed
  audit/finalize freshness gates.
- **Contract-preserving result finalization**: flexible output_contract parsing, strict schema
  respect, typed/no-default skeleton, required/enum/file validation, honest completion gates.

Evidence in this repository is limited to our own synthetic software regression (see
`verification/selftest_stdout.txt` and reproducible `tests/selftest.py`). It does **not** claim
official benchmark scores, hidden-case results, or a controlled human-subject efficiency gain.
Any comparison with baseline/commercial tools must be reproducible and measured under equal
conditions; qualitative design rationale is labelled as rationale, not measured gain.

## 7. Known limitations

- PDF extraction without OCR/layout model may miss/garble math, tables, ligatures, rotated
  labels; always confirm critical values on actual page.
- Template-specific branding may include non-standard placeholders/background shapes not fully
  described by theme XML; inspect/audit renders. Automatic fallback no-template style uses the
  Office default theme, not a designed house style.
- python-pptx/PowerPoint rendering differs across Office/LibreOffice, installed fonts and OS;
  pixel-perfect cross-platform fidelity is not guaranteed. export_record records observed
  backend, not universal equivalence.
- Editing grouped/WordArt/SmartArt/active content/animations/macros/signatures isn't supported;
  cross-master migration rebuilds content rather than preserving every original object.
- Native chart support covers standard types/annotations python-pptx exposes; complex error
  bars/significance brackets/fill patterns should stay original figure.
- Audit overflow/overlap uses conservative estimates, not pixel-perfect layout analysis; human/
  agent visual review is mandatory and may catch defects audit misses or false-positive warnings.
- `finalize` validates JSON structure/types/presence/hashes; it cannot validate truth of prose.
  Scientists remain responsible for final accuracy and disclosure.
