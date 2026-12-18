# Runtime contract, modes, artifacts, and rollback

This reference describes what the hidden Harness run provides and how Deck Forge behaves in
that environment. Actual `task.md`, `case.json`, `environment/resources.yaml`, templates and
materials always override examples in this bundle.

## 1. Inputs and outputs

| Location | Meaning |
|---|---|
| `/input/case.json` | Case identity, written task/work-order fields, and `output_contract`. Read raw keys; contracts vary across cases. |
| `/input/task.md` | Actual task, audience, duration, fixed slide count, edit instructions, output naming and full-source/uncertainty rules. Read it fully. |
| `/input/...` | Actual paper PDF(s), extracted figures/tables/data, `template.pptx`, `starting_deck.pptx` or other names. Inputs are read-only. |
| `environment/resources.yaml` | Preinstalled tool inventory if supplied. Never assume a tool is present just because a label exists. `forge.py doctor` probes the local runtime. |
| `/app/work` | Plans, extracted text, operations, candidates, snapshots, logs, failure records. |
| `/app/output` | Final actual artifacts and `result.json`. |

Final artifacts must be real files. A record naming an output-relative path that does not exist is
a contract error. Keep binary runtime outputs out of the submitted skill package; they are
produced by running the skill.

## 2. `init` and discovery

`forge.py init` performs deterministic discovery:

1. Validates `case_id` is present; it never invents one.
2. Parses `output_contract` in common forms: JSON Schema `properties`/`required`, `fields`
   map/list, `required_fields` list, or direct field map. It writes a neutral skeleton and
   reports ambiguous/unrecognized forms instead of guessing substantive values.
3. Scans `/input` (excluding work dirs) and records bytes/SHA-256/roles for each file.
4. Offers heuristic `template_candidates` and `starting_candidates`; filename/keyword clues are
   **hints**, not decisions. Confirm from `task.md` and `inspect`.
5. Extracts source text to `/app/work/extracted/*.txt` with page markers for PDFs (pypdf layout
   mode with fallback), paragraphs/tables for DOCX, text for PPTX, previews for CSV/XLSX, raw
   text/Markdown/LaTeX/HTML, metadata for images. It records `status`, `pages`, `chars`, notes
   and limitations.
6. Writes `/app/work/case_brief.json`, `/app/work/case_raw.json`,
   `/app/work/result_skeleton.json`, and `/app/output/result.json` (partial skeleton).

Extraction limits:

- PDF: pypdf is not a layout/OCR engine. Multi-column tables, superscripts, unit glyphs, ligatures
  and rotated labels may extract imperfectly. Use actual page text/vision/OCR tools for critical
  numeric checks. `empty_extraction` or warnings never mean the paper lacks the data.
- DOCX/XLSX: includes visible paragraphs/tables/previews, not embedded charts/images as numbers.
- Images: metadata only; no scientific data extraction.
- YAML resource manifests are inventoried as text; no YAML parser is required for generation.

If a generated `result.json` exists at init, existing values with matching `case_id` are merged
missing-only. `init` is safe to re-run while working.

## 3. Mode selection in detail

### Generate (`build`)

Use when the deliverable is a new talk from supplied research material, optionally on a real
editable template. `build` opens the template as the presentation package, removes only sample
slides from the deck's slide-id list/relationships, keeps all masters/layouts/theme, then adds
new slides using real layouts. The template file is never written. If no template is supplied,
the fallback uses python-pptx's default Office theme and scales the sample layouts/master
geometry to a true 16:9 canvas.

If a real template has sample content in its **master/layout decorations**, that decoration is
preserved; only sample slides are removed. If the template is actually an existing talk that
should keep its pages, use `edit` instead. If a template contains an initial styled slide users
expect to reuse, you may explicitly specify its layout or reproduce styling with native
elements—do not silently treat the whole template as a starting deck.

### Edit (`edit`)

Use when an existing talk must be revised surgically: wording/number corrections, data/table/
chart synchronization, notes changes, figure swaps, object moves, selected page additions/
removals/reordering. The starting deck is copied through python-pptx into a new output; the
input is never written. Unchanged slide parts keep their XML; the engine records before/after
fingerprints of every top-level shape, notes, and chart part.

For adaptation requiring a different master/template or wholesale re-theme:

- Do **not** claim in-place migration: python-pptx does not merge foreign masters/template theme
  into an existing deck safely.
- If the task requires output under the given template's master, reconstruct the talk using
  `build` on that template and record migration as a rebuild with content/evidence mapped.
- If the starting deck already uses the required master and only selected pages change, stay in
  `edit`; `add_slide` uses the base deck's own layouts.

### Hybrid content + structure edits

`edit` supports `add_slide` (using `render_slide`/layouts from the base deck), `move_slide`,
`delete_slide` and `add_text`/`add_image`/`add_table`/`add_chart`. For a large increase in new
pages plus changed audience/time, a clean template rebuild is often clearer and more reliable;
choose based on how much of the original deck must remain unchanged and what the task explicitly
asks to preserve.

## 4. Dependencies and real rendering

`forge.py doctor` prints versions/availability without changing state. Minimum generation/
editing dependencies: Python 3.9+, `python-pptx` (tested 1.0.2), Pillow, lxml. Chart creation
uses python-pptx's bundled chart writer and embedded workbook support (XlsxWriter).
Optional/used for extraction/verification: `pypdf`, `python-docx`, `openpyxl`.

Real export backends:

1. **Microsoft PowerPoint COM on Windows** (`POWERPNT.EXE` + PowerShell). `render` opens the
   deck read-only in a new COM instance, exports PDF via `SaveAs(..., 32)`, exports each slide
   PNG at the requested DPI dimensions, then closes. A version banner is recorded if available.
2. **LibreOffice** (`soffice`/`libreoffice`, or `SOFFICE` env var). Headless conversion with a
   temporary isolated user profile. PDF is copied atomically to the requested destination.
3. PDF→PNG rasterization when PowerPoint did not export PNGs directly: PyMuPDF (`fitz`),
   `pypdfium2`, Poppler `pdftoppm`, or `mutool` are attempted in order. More than one backend
   attempt is logged in `export_record.json`.

Verification after export: `%PDF-` signature, PDF size, page count equal to deck slide count,
exact expected count of PNGs with valid signature/dimensions/non-blank pixel variance, contact
sheet creation, and unchanged input PPTX hash. `export_record.json` records renderer backend,
command/attempts, timings, stdout/stderr tails, hashes, preview metadata and warnings. A zero
exit code without actual files is failure.

`render --font-record PATH` also writes a font record bound to the input hash: theme fonts,
literal fonts referenced in slides/charts/notes, embedded font files found under `ppt/fonts/`,
local availability from the Windows font registry or `fc-match`, likely substitutions, renderer
metadata, and limitations. Availability diagnostics do not prove glyph rendering; visual review
of actual PNGs remains required.

For edits, `forge.py pixel-diff` compares baseline and candidate PNGs rendered by the same
backend at the same DPI. Untouched pages should be pixel-identical; visible changes on
non-allowed slides are violations; optional `--region "SLIDE:x0,y0,x1,y1"` normalised rectangles
limit where allowed slides may change. `rendered_scope.json` records per-slide changed-pixel
counts/fraction/bbox, hashes and violations. `audit --rendered-scope ...` and `finalize
--rendered-scope ...` reject failed or stale rendered-scope reports. Pixel equality is visibility
scope evidence, not scientific correctness.

If no backend/rasterizer is available, a real PDF may exist while previews fail
(`partial_pdf_only`); record that exact state, do not substitute handmade screenshots as an
"Office export". Try the environment's declared office-renderer or a permitted dependency
installation when available.

## 5. Versioning and rollback

`build` and `edit` accept `--history /app/output/version_index.json --label vNNN --work-dir
/app/work`. Each successful run:

- stores the candidate deck by content in `/app/work/versions/<label>/<deckname>`;
- appends `{version,label,parent,created_at,status,reason,candidate_path,sha256,snapshot_path,
  report_path,operation,...}`;
- links parent to the previous `last_version`; duplicate explicit labels are suffixed
  (`-2`), never overwriting prior history;
- leaves `final_version` unset until `finalize` succeeds and marks the delivered label final
  (earlier final versions become `superseded`).

Rollback recipes:

- **Revert final PPTX**: copy `/app/work/versions/<good-label>/presentation.pptx` (actual stored
  filename) to the output path, rerender PDF/PNGs, audit and finalize again. Earlier report/
  diff/export records remain as history under work or output; never reuse a stale preview as
  current.
- **Revert to previous branch and try new edits**: copy the good snapshot to a new work baseline
  (or pass it as `--base`), then run `edit` with a new label. Do not rewrite history JSON by hand.
- **Regenerate**: restore previous plan JSON/ops JSON (keep them under `/app/work`), rerun
  `build`/`edit` with the same or new label. Inputs are never mutated, so this is deterministic
  aside from package timestamps/metadata.

## 6. Status, result contract, and failure semantics

The runtime asks for `result.json` with all original `output_contract` fields and `case_id`.
`init` skeleton + `finalize` merge make this auditable:

- **Result-first**: the grader reads `result.json` first, so `finalize` also writes a compact
  self-explanatory payload alongside the declared fields: `slides[]` (claims, bullets, notes,
  evidence, actual figures/tables/charts), `page_audit[]` six elements per slide,
  `template_rule_map[]`, `font_color_layout_mapping`, `requirements`, `coverage`,
  `verification.{blocking,advisory,information}`, `render`, `edit_log`, `artifacts`,
  `contract_coverage`, `result_summary`. It auto-discovers conventional report files in
  `/app/output`; explicit flags override. Keep debug manifests in work files, not inside result.
- **Blocking vs advisory**: hard blockers are missing/unreadable deck, missing/failed/stale real
  render, audit hard defects, failed edit/rendered scope, stale font record, or contract
  errors. Evidence-extraction mismatches and font-availability findings are recorded as
  advisories for manual source/glyph review and do not alone downgrade a complete deck. If no
  status was authored and core checks pass, finalize sets the allowed completion status; an
  explicit completion claim with unmet core prerequisites is rejected without overwriting a
  prior valid result.
- Preserve exact casing/nesting of declared field names and JSON types.
- `status` must be in the contract's enum. Use `partial` early; only claim completion when
  deliverable files, notes, render/audit/evidence checks and required contract fields are real.
- `complete` claims are gated by `finalize`: audit must be ok, render must be ok, both must bind
  to the current PPTX hash; if an evidence audit is supplied, missing/unverified entries block
  completion until resolved or status honestly set to partial.
- Authored `result_fields.json` fields must match declared names/types; `finalize` validates
  them and reports missing/extra/type/enum errors without overwriting a previously valid result.
  Its own result-first extension keys are operational metadata emitted by the tool, not
  fabricated scientific fields; declared contract fields remain mirrored at top level.
- For non-strict/absent contracts, `finalize` augments a useful operational envelope:
  `sources`, `uncertainty/uncertainties`, `artifacts`/`deliverable_files`, `verification`,
  `change_records`, `version`. These record facts and honest limitations, not invented scores.
- Every referenced output-relative file must exist. PDFs/PNGs must match the final deck hash.

Distinguish clearly in records:

| Category | Example | Status effect |
|---|---|---|
| Missing material | scanned source lacks machine-readable table; value not on visible page | partial if required output cannot be made; state gap |
| Evidence insufficient | task asks claim not supported by supplied paper | withhold claim instead of fabricating |
| Tool/render failure | LibreOffice missing / COM error / no rasterizer | keep editable deck and logs; partial |
| Scope violation | unauthorized shape changed | reject candidate, fix or rollback |
| Scientific limitation of source | small n, no interval reported | may still be `complete` deck if limitation is disclosed accurately |

Never put account credentials, API keys, tokens, `.env` contents, cookies, private local paths or
unrelated private data into outputs, README, logs or the submitted skill.
