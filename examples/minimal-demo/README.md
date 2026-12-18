# Minimal demo — synthetic fixture only

> **Illustration, not a formal case answer or benchmark result.** Every paper sentence, figure,
> table value and deck claim in this demo is invented only to exercise the software. The
> fixture generator creates binary inputs at runtime so the submitted skill package stays text-only.

## Files in this example

| File | What it illustrates |
|---|---|
| `generate_fixtures.py` | Creates a real 16:9 `template.pptx` with a removable sample slide, a five-slide `starting_deck.pptx`, two synthetic PNG figures, a synthetic `paper.md`, and a strict-contract `case.json` in a work directory. |
| `plan.json` | Nine-slide generation plan: cover, claim bullets, method, two-column comparison, original image, table, native chart + bullets, KPI cards, closing; each slide has planned seconds/notes/evidence. |
| `operations.json` | Five guarded edits to the starting deck: replace text (12%→15%), append notes, update one table cell (64→65), update native chart data, retitle chart. |
| `operations_advanced.json` | Structural/object operations: add sourced image, replace image, add text, rewrite title/body, add slide at position 2, move slide, delete slide. |
| `result_fields.example.json` | Example authored fields for the strict demo contract. **Adapt to the actual contract; do not copy as hidden-case output.** |

## Run the full walkthrough

From the skill directory or runtime (use a fresh directory):

```bash
D=/app/work/minimal-demo
mkdir -p "$D"
FORGE=/skills/weekly-skill/scripts/forge.py
python /skills/weekly-skill/examples/minimal-demo/generate_fixtures.py --out "$D/input"

python "$FORGE" init --case "$D/input/case.json" --work "$D/work" --output-dir "$D/out"
python "$FORGE" inspect "$D/input/template.pptx" --out "$D/work/template_inventory.json"
python "$FORGE" check-evidence --plan /skills/weekly-skill/examples/minimal-demo/plan.json \
  --brief "$D/work/case_brief.json" --out "$D/out/evidence_audit.json"

python "$FORGE" build \
  --plan /skills/weekly-skill/examples/minimal-demo/plan.json \
  --template "$D/input/template.pptx" \
  --out "$D/out/presentation.pptx" --report "$D/out/build_report.json" \
  --evidence-out "$D/out/evidence_map.json" \
  --history "$D/out/version_index.json" --work-dir "$D/work" --label v001 \
  --input-dir "$D/input" --expected-slides 9 --expected-minutes 6 --strict-time

python "$FORGE" render --pptx "$D/out/presentation.pptx" --pdf "$D/out/presentation.pdf" \
  --preview-dir "$D/out/previews" --report "$D/out/export_record.json" --dpi 144
python "$FORGE" audit --pptx "$D/out/presentation.pptx" --template "$D/input/template.pptx" \
  --plan /skills/weekly-skill/examples/minimal-demo/plan.json --case "$D/input/case.json" \
  --render-record "$D/out/export_record.json" --evidence-audit "$D/out/evidence_audit.json" \
  --out "$D/out/audit_report.json" --expected-slides 9 --expected-minutes 6
```

Open `previews/contact_sheet.png` and the nine `slide-NNN.png` pages. The synthetic generated
deck has nine slides, nine non-empty note sets, one native editable chart with zero-based axis,
one native table, matched-aspect synthetic images, and a theme byte-identical to the template.

## Scoped edit example

```bash
python "$FORGE" edit \
  --base "$D/input/starting_deck.pptx" \
  --operations /skills/weekly-skill/examples/minimal-demo/operations.json \
  --out "$D/edit_out/presentation.pptx" --report "$D/edit_out/edit_report.json" \
  --diff-out "$D/edit_out/deck_diff.json" --history "$D/edit_out/version_index.json" \
  --work-dir "$D/work" --label v001 --input-dir "$D/input"

python "$FORGE" render --pptx "$D/edit_out/presentation.pptx" --pdf "$D/edit_out/presentation.pdf" \
  --preview-dir "$D/edit_out/previews" --report "$D/edit_out/export_record.json" --dpi 120
```

Expected illustration output: five slides in/out, **zero** scope violations, three modified
slides (text+notes, table, chart), two unchanged slides; the input hash is unchanged. The
numeric edit lacks evidence in a deliberately negative test and is refused before writing a
candidate. `operations_advanced.json` demonstrates adding/replacing a picture, adding text,
inserting a page at position 2, moving a page, and deleting a page while still passing scope.

## Where is the authoritative check?

`python /skills/weekly-skill/tests/selftest.py --keep` builds these synthetic inputs in a fresh
temporary/selected directory and asserts all of the above, including real export when an Office
backend is installed, finalize contract checks and negative guards. Passing the synthetic
self-test is software evidence only—not a hidden-case score or scientific validation.

