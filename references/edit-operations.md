# Scoped edit operations for `forge.py edit`

An operations file is JSON: either `{ "operations": [...] }` (recommended) or a bare list.
Use `"ops"` as a list alias. Top-level metadata:

| Field | Purpose |
|---|---|
| `case_id` | Verbatim input id, copied to reports. |
| `reason` | Human/audit reason for this revision; copied into history. |
| `base_sha256` | Optional lock: edit refuses to run unless baseline hash matches. |
| `version` / `label` | Optional default label if `--label` omitted. |
| `expected_slide_count` | Optional final count check (CLI `--expected-slides` overrides). |

**Baseline is never modified.** `edit` loads the `--base` file, applies operations in memory to
an output copy, saves atomically, snapshots before/after by reopening the real files, and writes
`edit_report.json` + optional `deck_diff.json` + optional version history.

## Sequencing and targeting

- Operations run **in the order listed**. `slide` / `slide_number` / `page` is a **1-based index
  in the current deck at the moment the operation runs**.
- Do structural operations (`move_slide`, `delete_slide`, `add_slide`) last when possible, or
  re-inspect/renumber subsequent targets carefully. A safer complex workflow: make content edits
  first, save candidate vN, inspect it, then apply structure operations in a second edit run vN+1.
- Target a shape by `shape_id` (preferred; actual integer from `inspect`), `placeholder_idx`, or
  `placeholder_type` (`TITLE`, `BODY/OBJECT`, `SUBTITLE`). Some convenience ops choose a default
  title/body placeholder.
- Grouped shapes are not flattened by this editor; target top-level objects or use a new slide /
  native rebuild. `edit` fails loudly on unsupported targets instead of replacing the whole page.
- Coordinates/geometry in `box_in` and `move` are inches unless `move` uses `"units":"emu"` or
  `"pt"`. EMU integers relative to the slide for `box_in` are not accepted—use inches.

## Evidence guard and `evidence` entry

Every operation record may include `"evidence": [...]`. Entries can be a nonempty string or an
object with any of `source`, `page`/`pdf_page`, `locator`, `quote`/`verbatim`, `value`, `note`.

The engine **refuses before saving** when:

- text/title/body/cell/notes replacement changes the multiset of numeric tokens (numbers,
  decimals, exponents, percentages) and `evidence` is missing/empty;
- `set_text`/`set_body`/`set_cell`/`set_title` changes numeric tokens compared with the actual
  previous text and evidence is empty;
- `set_table` changes any numeric content and evidence is empty;
- `replace_image`, `add_image` (unless `"decorative": true`), `update_chart`, `add_chart`,
  or `add_table` containing numeric tokens is requested without evidence;
- `add_text` adds numeric tokens without evidence.

Non-numeric wording edits are allowed without evidence by the mechanical guard, but should still
carry evidence in the record when they change a scientific claim. The guard supplements—not
replaces—the agent's duty to verify quotes/locators and never invent values. Evidence objects are
copied into `edit_report.json` change records; `forge.py check-evidence` checks plan evidence,
not operations files, so verify edit evidence against the source page yourself.

## Operation reference

### 1. `replace_text` (alias `replace`, `text_replace`) — safest text change

```json
{"op":"replace_text","slide":4,"shape_id":12,
 "old":"reduced colony number by 60%","new":"reduced colony number by 62% (n = 3)",
 "all":false,
 "evidence":[{"source":"paper","page":7,"locator":"Results ¶2","quote":"reduced colony number by 62% (n = 3)"}]}
```

- Fields: `slide`, target (`shape_id` or placeholder selector), `old`/`before`/`find`,
  `new`/`after`/`replace` (empty string deletes), `all`/`replace_all` (default false).
- Operates within each paragraph's runs. It can replace an anchor spanning multiple rich-text
  runs while preserving formatting of surrounding text; replacement characters adopt the run
  style where the match starts. Exact text matching including punctuation/spacing.
- If `old` occurs more than once in the whole shape and `all` is not true, refused as ambiguous.
  If zero matches, refused. No other part of the shape/page changes.
- Works on text boxes and placeholder text; not table cells (use `set_cell`/`replace_cell`) or
  chart titles (use `set_chart_title`).

### 2. `set_text` / `rewrite_text` — replace whole text frame

```json
{"op":"set_text","slide":2,"shape_id":3,
 "expect":"Old full text if you want a guard","text":"New first paragraph\nNew second paragraph"}
```

- Fields: target, optional `expect`/`old`/`old_text` (must equal current frame text exactly),
  `text`/`new`/`after`.
- Single text frame rewrite; newline splits paragraphs. The first run's size/bold/italic/colour/
  font and first paragraph properties are carried to new runs. This resets local formatting
  variation inside the frame—use `replace_text` when you only need a local anchor.

### 3. `set_title` (alias `replace_title`)

```json
{"op":"set_title","slide":2,"text":"Catalyst B raises yield from 58% to 64%","expect":"Catalyst B raises yield"}
```

- Uses `slide.shapes.title`/title placeholder unless `shape_id`/placeholder selector supplied.
- Optional `expect`/`old` must match current title exactly. Numeric changes require evidence.
- Whole-title rewrite preserving first run style (see `set_text`).

### 4. `set_body` (alias `replace_body`, `set_bullets`)

```json
{"op":"set_body","slide":3,"shape_id":3,
 "bullets":["Short point one",{"text":"Second point","level":1,"size":18}],
 "evidence":[{"source":"paper","page":2,"locator":"Methods","note":"If numeric tokens changed"}]}
```

- Target defaults to first body/object placeholder; override by `shape_id`/`placeholder_idx`.
- Content keys: `bullets`, `paragraphs`, `body`, or `text` (string or list). Paragraph objects use
  `text, level, size, bold, italic, color, bullet, space_after` as in plan schema.
- Captures existing first run style (size/bold/etc) and alignment, then writes new paragraphs;
  on a template body placeholder bullet formatting inherits from the layout; on a textbox
  bullets are explicit. Optional `size`, `bold`, `italic`, `color`, `space_after_pt`,
  `line_spacing`, `bullet_char`.
- Numeric changes against the old frame require evidence. Whole body rewriting resets local
  formatting variation inside the body.

### 5. `set_notes` (alias `edit_notes`, `replace_notes`)

```json
{"op":"set_notes","slide":2,"notes":"New speaker note for this page.","append":true,
 "evidence":[{"source":"paper","page":1,"locator":"Synthetic instruction","note":"Only needed if numbers changed"}]}
```

- Fields: `slide`, optional `expect`/`old`/`old_notes` exact current notes, `notes`/`text`/`new`/
  `after` (string, list or structured dict rendered by `format_notes`), `append` boolean.
- `append:true` appends with newline; default replaces. Empty notes clears notes.
- Notes changes never alter visible slide objects; `edit_report`/`deck_diff` record notes hash
  change. Numeric note changes require evidence.

### 6. `set_cell` and `replace_cell`

```json
{"op":"set_cell","slide":5,"shape_id":16,"row":2,"col":1,"old":"64","new":"62",
 "evidence":[{"source":"paper","page":7,"locator":"Table 3","value":"62"}]}
```

- Shape must be a native table. `row`,`col` are **zero-based** (`col` alias `column`).
- `set_cell`: optional `old`/`before` must equal current cell text exactly; replaces whole cell
  text preserving first-run style/size/colour. Newlines allowed.
- `replace_cell`: old/anchor substring → new inside cell paragraphs with run-preserving replace;
  optional `find` as anchor alias, `all` boolean. Fails if anchor absent.
- Numeric change requires evidence. Use multiple cell ops for scattered updates; keep title,
  caption, notes and charts synchronized manually (and record each).

### 7. `set_table` — whole same-size matrix

```json
{"op":"set_table","slide":5,"shape_id":16,
 "rows":[["Catalyst","Yield (%)","n"],["A","58","3"],["B","62","3"]],
 "expect": "optional note",
 "evidence":[{"source":"paper","page":7,"locator":"Table 3","value":["58","62"]}]}
```

- Matrix must match existing rows×cols exactly (no resizing/merging). Each cell is replaced in
  place preserving first-run style; changed cells listed in report. Numeric changes require
  evidence. For resized tables add a native table (delete old if intended) or rebuild.

### 8. `replace_image` (alias `swap_image`, `replace_picture`)

```json
{"op":"replace_image","slide":4,"shape_id":14,"path":"assets/fig2b-p7.png",
 "alt":"Updated Fig. 2b: yield vs time","name":"DF_Fig2b",
 "evidence":[{"source":"paper","page":7,"locator":"Fig. 2b","note":"Replaced with original figure extracted from p.7"}]}
```

- Target must be a picture. `path`/`image`/`asset_path`/`file` resolves from input dir, ops dir,
  work dir, cwd. Evidence is always required.
- New image is placed with contain-fit inside old shape's box (aspect ratio preserved, centered),
  at the old z-order slot; old picture removed. New picture gets a new `shape_id`; report records
  `old_shape_id` → `new_shape_id`. Alt text from `alt`/`alt_text`/`caption`/filename.
- Does not add caption; add/edit caption text separately if figure identity/caption changed.
  Crop is reset; do not crop axes/labels/scale bars. Original input media untouched.

### 9. `update_chart` (alias `replace_chart_data`, `set_chart_data`)

```json
{"op":"update_chart","slide":4,"shape_id":17,
 "categories":["A","B"],
 "series":[{"name":"Yield (%)","values":[58,62]}],
 "evidence":[{"source":"paper","page":7,"locator":"Table 3","value":"62"}]}
```

- Target must be native chart. Replaces chart data in place via `chart.replace_data`, preserving
  chart type/style and updating its embedded editable workbook + cached values. Evidence always
  required.
- Category charts: `categories`/`new_categories` list + `series`/`new_series` list of
  `{name, values}` matching categories length. Scatter/XY: series with `points:[{x,y},...]` or
  equal-length `x_values`/`y_values`. Number of series/points may change.
- **Also check chart title, axis titles, slide bullets/title, captions, table and notes** for the
  same numbers; update each affected object with its own matching evidence. A chart update does
  not automatically rewrite other text or auto-fix axis min/max. Use `set_chart_title`/other ops.
- If error bars/significance annotations are needed and existing chart can't represent them,
  replacing picture with original sourced figure is usually more honest than a misleading chart.

### 10. `set_chart_title` — chart title and optional axis titles

```json
{"op":"set_chart_title","slide":4,"shape_id":17,"title":"Yield comparison (n = 3)",
 "x_title":"Catalyst","y_title":"Yield (%)",
 "evidence":[{"source":"paper","page":1,"note":"Only if numeric tokens changed"}]}
```

- `text`/`title`/`new` sets chart title; empty removes title. Optional `x_title`/`y_title`
  update axis titles (empty removes). Chart style unchanged. Numeric token changes require
  evidence.

### 11. `move` (alias `resize`, `move_shape`) — geometry only

```json
{"op":"move","slide":4,"shape_id":14,"x":7.9,"y":1.8,"w":3.2,"h":2.4,"units":"in"}
```

- At least one of `x/left/left_in`, `y/top/top_in`, `w/width/width_in`, `h/height/height_in`.
  `units` default inches; `emu` or `pt` supported. Only provided properties set. Does not
  re-flow text or auto aspect-fit; inspect/audit rendered output. Keep pictures within their
  ratio or re-place with replace_image if resizing changes distortion.

### 12. `delete_shape` / `remove_shape`

```json
{"op":"delete_shape","slide":7,"shape_id":21,"reason":"optional"}
```

- Removes one top-level shape. Refuses title placeholder unless `"force": true`.
  Does not clean up now-unused relationships/animations; avoid on complex chart/animated groups.

### 13. `add_text` / `add_textbox` — new native text box

```json
{"op":"add_text","slide":8,"box_in":[0.8,5.7,5.4,0.8],
 "paragraphs":[{"text":"Takeaway: ...","size":18,"bold":true,"color":"accent1"}],
 "anchor":"middle","align":"left","name":"DF_AddedTakeaway",
 "evidence":[{"source":"paper","page":7,"note":"Required if text includes numeric tokens"}]}
```

- `box_in`/`box` `[left,top,w,h]` inches or `x,y,w,h`. Content `paragraphs`/`bullets`/`text`/
  `body`; style `size`/`font_size`, `color`, `bold`, `align`, `anchor`, `margins`,
  `bullet_char`, `space_after_pt`, `line_spacing`, `name`. Native editable textbox appended to
  top z-order. Numeric tokens require evidence. Check it does not overlap existing content.

### 14. `add_image` / `add_picture`

```json
{"op":"add_image","slide":6,"path":"assets/fig3.png","box_in":[7.3,1.8,4.6,3.2],
 "caption":"Fig. 3, p. 8 — ...","alt":"...","name":"DF_AddedFig3",
 "evidence":[{"source":"paper","page":8,"locator":"Fig. 3","note":"Original figure placed, not redrawn"}]}
```

- `path`/`image`/`file`; box required. Evidence required unless `"decorative": true` for a
  genuinely decorative non-scientific asset. Contain-fit, native ratio, optional caption below
  (takes height from same box) with separate caption textbox. Alt from `alt`/`caption`/filename.

### 15. `add_table` / `add_chart`

```json
{"op":"add_table","slide":6,"box_in":[1.0,1.9,8.0,3.0],
 "rows":[["A","58"],["B","62"]],"header":true,"caption":"...","evidence":[{"source":"paper","locator":"Table 3"}]}
```

- Fields mirror plan `table`/`chart` objects plus `box_in`. Table numeric tokens or any chart
  requires evidence. `add_chart` needs `chart_type`, `categories`, `series` (or scatter data),
  optional title/axis/data_labels/number_format/caption. The new chart is native/editable.

### 16. `move_slide`

```json
{"op":"move_slide","slide":7,"to":3}
```

- Both 1-based current positions. Pops source and inserts at `to` in final order. Relative order
  of surviving slides may change only when this op exists; otherwise scope checker flags it.
  Speaker notes/media travel with the slide as one part. Update any "see slide N" references in
  captions/notes yourself after reading the new order.

### 17. `delete_slide`

```json
{"op":"delete_slide","slide":7}
```

- Removes slide id and relationship; cannot delete only remaining slide. Record reason and
  handle now-dangling references/citations in other pages. Do not silently drop required pages.

### 18. `add_slide`

```json
{"op":"add_slide","to":5,
 "slide_spec":{"role":"result","title":"...","bullets":["..."],"notes":{"transition":"..."},
               "evidence":[{"source":"paper","page":7,"value":"62%"}]}}
```

- `slide_spec`/`spec`/`data` uses the same slide object schema as plan (`title`, role, bullets,
  visual, elements, notes, etc.). Added at end using base deck's real layouts, then moved to
  optional 1-based `to`/`position`. Native objects/notes created. `forge` page numbers on any
  DF_PageNumber shapes are renumbered sequentially after structural ops; template-native slide
  number fields update in PowerPoint. Evidence guard for numeric text/elements applies during
  plan construction? `add_slide` renderer does not itself require evidence for numeric strings
  inside slide_spec, so include real `evidence` in the slide_spec/report and verify manually.

## Diff and scope verification

After saving, the engine reloads baseline and candidate and computes:

- Per-slide stable `slide_id`, old/new index, status `unchanged|modified|reordered-only|added`;
- changed top-level shapes by canonical XML hash **or chart part blob hash** (data/caches);
- added/removed shape ids, text before/after, notes change (hash + preview), title/shape type;
- removed slides; row/column order changes; summary counts.

Expected allowed changes are derived from applied operations:

- shape-change ops allow only their targeted `shape_id` on that slide id; notes ops allow that
  slide's notes; `replace_image` allows old removal + new picture id; `add_*` allows only newly
  created ids; `add_slide` allows all its objects; delete/move slide allowances as recorded.
- `scope_violations` lists any changed slide/shape/notes/order not authorized. In default strict
  mode nonzero exit after report written; candidate remains for inspection—do not deliver it.
  Fix the operation targeting or restore the good snapshot. `--allow-out-of-scope` is only for
  debugging; never use it to hide unauthorized changes.
- All unchanged slides must retain identical top-level shape XML and notes. Note that python-pptx
  may normalize package metadata/timestamps, so whole-file SHA always differs; per-slide part
  hashes/XML comparisons are the evidence of minimal scope.

## Rendered pixel scope (`forge.py pixel-diff`)

Package XML scope and visible scope answer different questions. The first proves that untouched
objects were not rewritten; the second proves that they did not change on screen after real
rendering. Run both for edits:

1. Render the frozen baseline and the candidate with the **same backend and DPI**:
   `forge.py render --pptx /input/starting_deck.pptx --pdf /app/work/baseline/before.pdf
   --preview-dir /app/work/baseline/previews --report /app/work/baseline/export_record.json
   --dpi 144 --no-contact-sheet` (baseline file is never modified), then render the candidate to
   `/app/output/previews`.
2. Run `forge.py pixel-diff --before-dir <baseline previews> --after-dir /app/output/previews
   --allow <edited slide numbers> [--region "SLIDE:x0,y0,x1,y1" ...] --before-pptx
   /input/starting_deck.pptx --after-pptx /app/output/presentation.pptx --out
   /app/output/rendered_scope.json`.

Behavior:

- Images are converted to RGB and compared per pixel. A pixel counts as changed when any channel
  differs by more than `--threshold` (default 8/255; increase slightly only for known nondeterministic
  renderers, never to hide real change). Slides with zero / below `--min-fraction` changed pixels
  are `identical` if not allowed, `allowed_unchanged` if allowed (normal for notes-only edits).
- An allowed slide with visible change is `allowed_changed`. A non-allowed slide with visible
  change is `out_of_scope` and makes the command exit 1.
- Optional `--region "SLIDE:x0,y0,x1,y1"` uses normalized coordinates from slide upper-left (0,0)
  to lower-right (1,1); repeat for multiple rectangles/slides. On an allowed slide with region(s),
  every changed pixel must fall inside at least one allowed rectangle. Otherwise status is
  `region_violation` with outside pixel count/bbox. Include a small margin around the intended
  region to accommodate antialiasing/line growth; do not use it to hide unrelated edits.
- Report includes per-slide changed pixel count/fraction, mean absolute channel difference,
  bounding box in pixels and normalized coordinates, before/after PNG SHA-256 and optional
  before/after PPTX hashes, plus summary/violations. Missing previews or dimension mismatch are
  violations when relevant.
- `forge.py audit --rendered-scope /app/output/rendered_scope.json` requires `ok` and a matching
  candidate PPTX hash. `finalize --rendered-scope ...` similarly blocks completion on failure or
  stale candidate hash; pass it with `--edit-report` in edit mode.

Limits: pixel diff catches visible leakage/collateral change but does not know whether the changed
pixels are the *right* change or scientifically correct. Visual inspection of the changed page and
its neighbours remains mandatory. Both renders must use the same backend/DPI/fonts; don't compare a
PowerPoint preview against a LibreOffice preview as if identical rendering were expected.

## Rollback and multi-round revisions

1. Keep each iteration's `operations.json` under `/app/work/ops_vNNN.json`.
2. Each run with `--history` creates a snapshot. If a run fails a visual check after being
   generated, do not finalize it; fix ops from the last good snapshot.
3. To undo a just-applied operation, either re-run from last good snapshot with corrected ops,
   or apply the inverse op with evidence/old anchors verified against the current candidate.
   Snapshot rollback is cleaner and leaves a clear audit trail.
4. When multiple rounds occur, label versions `v001`, `v002`, … and record what changed and why
   in operations `reason` + `version_index.json`. Final only marks the delivered label.

## Unsupported / needs rebuild

- Changing master/theme of an existing deck while preserving all objects.
- Editing text inside grouped/WordArt/SmartArt/chart legend item pixels, animations/morph,
  embedded videos/active content, macros/signatures, comments, custom XML.
- Exact table row/column resizing, added/removed columns, merged-cell restructuring.
- Adding native error bars/statistical annotations beyond what python-pptx exposes.
- Extracting numeric data from raster plots by eye.

For these, preserve the original sourced object (honest limitation), add a new native component
beside it, or rebuild from the actual template into a new deck. Disclose what remains not done.
