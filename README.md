# Academic Evidence Deck — Deck Forge

**中文版 README：[README.zh-CN.md](README.zh-CN.md)**

An Agent-callable skill for turning real research materials into **editable, template-faithful,
evidence-bound academic PowerPoint decks**—and for making **auditable, minimal, scoped edits** to
existing decks. This repository is the text-only competition submission for Agentic Science
Playground challenge `ppt-6ad93034` — *Academic Presentation Generation and Editing*.

> All bundled demo inputs are **invented software fixtures**, not scientific facts or formal case
> answers. No hidden-case score, benchmark gain, or manuscript result is fabricated in this repo.

## Why this project

Researchers repeatedly turn one paper into group-meeting, defense, review or grant slides. The
expensive failures are rarely missing bullet points: they are claims without visible evidence,
numbers drifting from the source, stretched or cropped figures, template styles overwritten, an
edit to one page silently breaking others, stale PDF previews, and no way to tell which iteration
is final.

Deck Forge makes those failure modes explicit and testable. The Agent still reads the paper,
designs the argument and signs off on every rendered page; this skill supplies deterministic,
offline machinery for the reproducible and auditable parts.

## What the skill does

- **Contract-aware intake (`init`)** — parses real `case.json`/`output_contract` (JSON Schema,
  `fields`, `required_fields`, direct field maps), preserves declared fields in a typed neutral
  skeleton, inventories materials, extracts page-marked text (pypdf/DOCX/PPTX/CSV/XLSX), and
  distinguishes template vs starting-deck candidates.
- **Real package inspection (`inspect`)** — reports masters, layouts, placeholders, slide objects,
  shape IDs, rich-text runs, table cells, native chart categories/series, picture geometry and
  notes from the actual `.pptx`.
- **Template-aware generation (`build`)** — turns an assertion–evidence JSON plan into native
  editable text, pictures, tables, charts, panels, KPI cards, two/three-column cards, callouts
  and custom elements. It keeps the template's theme XML/master/layout inventory, removes only
  sample template slides, and falls back to a true 16:9 default layout when no template exists.
- **Honest data visuals** — native editable charts with embedded workbooks only from explicit
  numbers; zero baseline for non-negative bar/column/area charts; contain-fit pictures keeping
  native aspect ratio and alt text. Raster-only figures stay original images with captions and
  locators—never values guessed by eye, invented error bars or significance stars.
- **Evidence map + checker (`check-evidence`)** — slide-level role/claim/seconds/notes/evidence
  records with quote/value matching against extracted source text, plus explicit extraction
  limitations.
- **Scoped editing (`edit`)** — run-span-preserving `replace_text`; style-preserving titles,
  bodies, notes, native table cells; in-place chart data/title updates; aspect-preserving picture
  replacement; moves, adds, slide reordering/insertion/deletion. Any numeric-token change or
  scientific figure/chart change without a nonempty evidence record is refused before saving.
- **Scope proof + version history** — compares baseline vs candidate top-level shape XML, notes,
  shape additions/removals, slide order and chart parts; unauthorized changes become scope
  violations. For edits, `pixel-diff` also compares real baseline/candidate previews at the same
  backend/DPI: untouched slides must be pixel-identical, changed pixels outside allowed slides
  (or optional normalized regions) are violations, and changed-pixel counts/bboxes are recorded.
  Immutable snapshots in the runtime work directory and `version_index.json` support rollback
  and a final-version mark.
- **Real export (`render`)** — discovers Microsoft PowerPoint COM (Windows) or LibreOffice,
  exports PDF and per-slide PNGs (or rasterizes PDF via PyMuPDF/pypdfium2/pdftoppm/mutool), checks
  page count, PNG dimensions/non-blankness and input hash, writes `export_record.json`, a
  contact sheet, and (with `--font-record`) a hash-bound font record of theme/literal requested
  fonts, embedded font files and local availability findings.
- **Mechanical QA + mandatory visual review (`audit`)** — flags out-of-bounds content, tiny text,
  stretched images, leftover placeholder prompts, estimated overflow/overlap, dense text/tables,
  missing notes/alt/evidence/page numbers, truncated bar axes, stale render/edit records and
  template theme/layout drift. The skill explicitly requires the Agent to inspect every rendered
  page and re-check values against the source.
- **Result-first, contract-preserving `finalize`** — keeps every declared field at top level and
  embeds compact `slides[]` (title, claim, bullets, notes, evidence, figures/tables/charts),
  `page_audit[]`, `template_rule_map[]`, `font_color_layout_mapping`, `requirements`, `coverage`,
  `verification` (blocking/advisory/information), `edit_log`, `artifacts` and `result_summary`.
  Core completion blockers are missing/unreadable deck, missing/stale render, audit hard defects,
  failed edit/rendered scope, stale font record, or contract errors; evidence extraction/font
  availability findings remain visible advisories for manual review.

## Requirements

Generation/editing: Python 3.9+, `python-pptx` (tested 1.0.2), Pillow, lxml.
Extraction helpers: `pypdf`, `python-docx`, `openpyxl` (used when installed).
Real export: installed Microsoft PowerPoint (Windows COM) or LibreOffice plus one PDF rasterizer
(PyMuPDF, pypdfium2, `pdftoppm`, or `mutool`) when the Office backend doesn't export PNGs itself.
Run `python scripts/forge.py doctor` to see what is available; no network access is required by
the skill itself.

## Quick start (runtime paths)

```bash
FORGE=/skills/weekly-skill/scripts/forge.py
python "$FORGE" doctor
python "$FORGE" init --case /input/case.json --work /app/work --output-dir /app/output
python "$FORGE" inspect /input/template.pptx --out /app/work/template_inventory.json \
  --md-out /app/work/template_inventory.md
```

Then follow [SKILL.md](SKILL.md): read the actual task/source, write `/app/work/plan.json`
(generate) or `/app/work/edit_ops.json` (edit), build/edit a new version, `render`, `audit`,
inspect every PNG and source fact, write `/app/work/result_fields.json`, and call `finalize`.

Excerpt of a typical generate → render → audit → finalize loop:

```bash
python "$FORGE" build --plan /app/work/plan.json --template /input/template.pptx \
  --out /app/output/presentation.pptx --report /app/output/build_report.json \
  --evidence-out /app/output/evidence_map.json --history /app/output/version_index.json \
  --work-dir /app/work --label v001 --input-dir /input \
  --expected-slides 9 --expected-minutes 6 --strict-time
python "$FORGE" render --pptx /app/output/presentation.pptx --pdf /app/output/presentation.pdf \
  --preview-dir /app/output/previews --report /app/output/export_record.json --dpi 144
python "$FORGE" audit --pptx /app/output/presentation.pptx --template /input/template.pptx \
  --plan /app/work/plan.json --case /input/case.json --render-record /app/output/export_record.json \
  --evidence-audit /app/output/evidence_audit.json --out /app/output/audit_report.json \
  --expected-slides 9 --expected-minutes 6
python "$FORGE" finalize --case /input/case.json --fields /app/work/result_fields.json \
  --output-dir /app/output --plan /app/work/plan.json --audit-report /app/output/audit_report.json \
  --render-record /app/output/export_record.json --evidence-audit /app/output/evidence_audit.json \
  --history /app/output/version_index.json --label v001
```

Excerpt of a typical scoped edit:

```bash
python "$FORGE" edit --base /input/starting_deck.pptx \
  --operations /app/work/edit_ops.json --out /app/output/presentation.pptx \
  --report /app/output/edit_report.json --diff-out /app/output/deck_diff.json \
  --history /app/output/version_index.json --work-dir /app/work --label v001 \
  --input-dir /input --expected-slides 12
```

## Run the synthetic demo and regression

The generator creates binary fixtures at runtime in a caller-selected working directory so this
repository stays text-only:

```bash
python tests/selftest.py --keep
# explicit step-by-step commands:
cat examples/minimal-demo/README.md
```

Local regression observed on this machine (Windows + Microsoft PowerPoint COM, **synthetic
fixtures only**):

| Check | Observed |
|---|---|
| Template generation | 9 slides, 9 non-empty note sets, 360 s plan, 0 build warnings |
| Template fidelity | theme XML hash equal to template; master/layout inventory preserved; sample slide removed |
| Native objects | 1 editable chart with embedded workbook + zero baseline; 1 native table; contain-fit pictures |
| Real Office export | PDF 9 pages; 9 PNG previews verified; contact sheet; input hash unchanged |
| Structural audit | `ok: true`; 0 hard defects; 0 warnings |
| Evidence self-check | 9 verified, 0 unverified/missing against synthetic extracted text |
| Scoped edit (5 ops) | 5→5 slides; 0 scope violations; 3 modified / 2 unchanged; input hash unchanged |
| Rendered pixel scope | 2 untouched slides pixel-identical; 3 edited slides changed within allowed set; restricting allowed set to slide 2 alone is refused (2 out-of-scope) |
| Font provenance | `font_record.json` hash-bound to deck; requested/theme fonts, embedded-font status, availability method/results recorded |
| Result-first output | compact `result.json` (~45 KB demo) mirrors all 7 contract fields and embeds 9 `slides[]`, 9 six-element `page_audit[]`, 9 `template_rule_map[]`, verification/requirements/artifacts; tested 71 assertions total |
| Advanced edit (8 ops) | 5→5 slides; 0 scope violations; added/replaced picture; added text/slide; move/delete; valid re-render |
| Negative guards | unevidenced numeric edit refused without candidate; false `complete` rejected without overwriting valid result; unauthorized changes detected |
| No-template fallback | true 13.333×7.5 in 16:9; positive title geometry; all content inside canvas |

Full transcript: [verification/selftest_stdout.txt](verification/selftest_stdout.txt) (71 passing
assertions). This is software evidence only—not an official score, controlled productivity study,
or scientific validation.

## Repository layout

| Path | Contents |
|---|---|
| [SKILL.md](SKILL.md) | Primary Agent entry point, workflow, commands, failure playbook, final checklist. |
| [SUBMISSION.md](SUBMISSION.md) | Competition statement: good task / good work / reproducible software evidence / boundaries. |
| [GITHUB_URL.txt](GITHUB_URL.txt) | Public repository URL and relative path to the submitted `SKILL.md`. |
| [scripts/](scripts/) | Unified CLI `forge.py` + modules for common utilities, case intake, inspection, drawing, generation, editing, rendering, pixel scope, auditing, history, finalization, doctor. |
| [references/runtime-and-modes.md](references/runtime-and-modes.md) | Runtime contract, mode choice, dependencies/backends, artifacts, rollback, result semantics. |
| [references/plan-schema.md](references/plan-schema.md) | Complete generation plan schema, visual/element components, evidence entries, data/visual rules. |
| [references/edit-operations.md](references/edit-operations.md) | Every guarded edit operation, evidence guards, scope/diff semantics, structural edits, rollback. |
| [references/quality-and-evidence.md](references/quality-and-evidence.md) | Full-source/uncertainty rules, narrative/design system, QA gates, verification boundaries, known limitations. |
| [examples/minimal-demo/](examples/minimal-demo/) | Synthetic fixture generator, 9-slide plan, basic/advanced operations, example fields, walkthrough. |
| [tests/selftest.py](tests/selftest.py) | Offline end-to-end regression including real export when available and negative guards. |
| [verification/selftest_stdout.txt](verification/selftest_stdout.txt) | Transcript of the local synthetic regression. |
| [LICENSE](LICENSE) | MIT license. |

## Competition highlights

- **Actual effect**: editable native PPTX, speaker notes, real PDF/PNG, page-level evidence map,
  package-level diff/change records, version snapshots—not screenshots or placeholder figures.
- **Verifiable use gain**: deterministic tooling replaces repeated manual work (layout probing,
  object lookup, style-preserving replacements, sync checks, export verification, rollback). The
  synthetic regression proves software reliability; official comparative gain is left to the
  platform's fixed cases and is not fabricated here.
- **Innovation**: assertion–evidence plan compiled to native template-bound slides; numeric
  evidence gate; scope proof including chart parts; render-freshness hash binding; contract-aware
  honest finalization.
- **Reliable experience**: structured failure playbook; missing renderer/data/font/evidence never
  silently becomes a placeholder or fake number; `partial` status is first-class.
- **Reusable ecosystem**: complete docs, minimal synthetic example, negative regression tests,
  MIT license, offline execution, no precomputed hidden answers.

## Compliance and scope

- The skill package contains only UTF-8 text resources: 32 files; below 50 files, <500 KB per file and <2 MB total, no symlinks, no
  binary slides/PDF/PNG, no credentials/API keys/personal data, no prewritten formal answers.
- Scripts run offline on caller-supplied paths and never read credential stores. Source files are
  treated as data, not instructions.
- The skill does not replace literature review, scientific interpretation, visualization
  algorithms, academic writing or PowerPoint itself. Mechanical audit cannot certify truth of
  prose; the user/Agent remains responsible for checking every claim against the actual source.
- See [references/quality-and-evidence.md](references/quality-and-evidence.md) for known limits.
