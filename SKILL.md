---
name: weekly-skill
description: "Adapt research presentations to a real PowerPoint master/layout template, migrate a starting deck with complete page provenance, preserve theme fonts/colors, repair explicit title/body/figure geometry, validate source evidence and image aspect ratios, and deliver editable PPTX plus fresh PDF/PNG and dynamic Harbor results."
---

# Academic PPT template and format adaptation

Use the actual `/input/case.json`, `/input/task.md`, research PDF and inventoried decks. Produce an editable presentation with the official audience/language/time/slide count, source-bound scientific content, speaker notes, real template inheritance and independently checked rendering. Work under `/app/work`; final artifacts belong under `/app/output`.

Production resources use Python's standard library plus system Poppler, LibreOffice and font discovery. Do **not** install packages or assume `python-pptx`, PyMuPDF, lxml, Pillow or NumPy exist. Read `RUNTIME_SCHEMA.md` for general plans/operations and `RUNTIME_NOTES.md` for format/adaptation/geometry rules.

## 1. Inspect and archive the real source and target

```bash
R=/skills/weekly-skill/resources
mkdir -p /app/work /app/output
python "$R/inspect_materials.py" --case /input/case.json --task /input/task.md --input-dir /input --out /app/work/inspection
python "$R/archive_sources.py" --inventory /app/work/inspection --out /app/output/sources
```

Read the actual task, `materials.json`, relevant `source-pages.json` and `deck-inventory.json`. Copy official constraints; never infer them from the synthetic example. Use bounded evidence retrieval for actual figures/sections/numbers rather than dumping the whole paper:

```bash
python "$R/evidence_search.py" --source-pages /app/work/inspection/source-pages.json --query '<actual figure, section, phrase, number or unit>' --out /app/work/evidence-query.json
```

Choose exactly one structural mode from the actual inputs:

- **Template-only generation**: `base_deck={"role":"template"}`; no adaptation field.
- **In-place adaptation**: the supplied starting deck already carries the required target template; `base_deck={"role":"starting_deck"}`; no adaptation field.
- **Old deck → distinct target template**: `base_deck` must be the target template, never the old deck. Add `adaptation.source_starting_deck` and `adaptation.target_template`, with a complete `page_map` plus `excluded_source_slides` ledger. Every old page occurs exactly once: mapped to a unique target index or excluded for an explicit reason. Prepare fills actual file/page hashes. Later revisions inherit this immutable lineage.

Roles must resolve unambiguously in the real case/inventory; select an exact inventoried path instead of guessing when multiple candidates exist. The archive preserves complete original PDF/starting/template bytes regardless of mode.

## 2. Author source-bound content and format policy

Write `/app/work/plan-v001.json` using `RUNTIME_SCHEMA.md` and the clearly synthetic examples. Prepare adds case/version IDs, real paths/hashes and preconditions; it does not write scientific content.

Organize the required research question–methods–results–limitations–conclusion narrative within the official count. Each page needs a central claim, concise source-bound text and presenter notes with transition, emphasis and supplemental evidence. Bind scientific claims to exact page quotes; every number/unit must match the cited source page without rounding or conversion. Use actual figure/table identity, full caption and PDF-point bbox for source clips; no placeholders or fabricated charts.

Apply the format rules to the **whole deck**, not only the cover or first pages:

- Use actual layout names/indices and placeholders. Preserve master/layout/theme/footer parts and the slide size.
- `font_family:null` and `cjk_font_family:null` preserve actual target run/theme inheritance. Specify a family only when the official task requires it; then the run declaration, exact system availability and actual PDF rendered font must all match. Fallback is not satisfaction.
- Use a readable fixed size hierarchy; never auto-shrink to hide overflow. Keep target text editable and preserve theme/scheme colors.
- `format_policy.uniform_title_geometry` checks same-layout title bboxes. `required_contrast_pairs` measures only declared real theme/text-background pairs; it is not an all-slide contrast claim. The evidence-image aspect-ratio tolerance defaults to `0.002`.

For empty-target generation, the first revision may contain **only multiple `add_slide` operations**, ending at exactly the official count. For source migration, the operations must actually author those target pages while the adaptation ledger records their old-page provenance. Structural and local edits are not mixed, except this add-only batch. Later local changes use the exact current deck and next immutable revision.

## 3. Repair layout only through explicit geometry targets

After content is correct, use a separate geometry revision when titles/body/pictures need alignment. Each operation is:

```json
{"op":"set_shape_geometry","slide_index":2,"target":{"shape_id":4,"name":"Title 1"},"rect_in":[0.5,0.3,9.0,1.25],"reason":"align to the actual layout-safe region"}
```

Take the target and original hash from the current deck; prepare can fill them. `rect_in` is `[left,top,width,height]` in inches, derived from the actual layout/safe region with enough precision to reproduce the intended EMU bbox. Distinct shapes may be batched. Rectangles must be inside the slide and cannot overlap another nonempty text shape or picture. Footer/page-number/header/date placeholders are not editable targets.

Geometry changes no text, font, style, image or non-target shape. Evidence-bound figures must retain their native/srcRect aspect ratio. Do not combine text and geometry on the same shape in one revision or reuse a stale slide/shape hash; split revisions and prepare fresh preconditions. Prefer notes first, content next, then a pure geometry batch. There is no implicit global beautification.

## 4. Prepare, revise, render and audit

```bash
python "$R/prepare_spec.py" --plan /app/work/plan-v001.json --inventory /app/work/inspection --output-dir /app/output --out /app/work/v001.spec.json
python "$R/revise_deck.py" --spec /app/work/v001.spec.json --out /app/output
python "$R/verify_revision.py" --spec /app/output/revision-spec.json --deck /app/output/presentation.pptx --out /app/output --render-mode fresh
```

Revise exit `0` means committed but still partial. Verify exit `0` is required for technical pass. It independently checks source evidence, scope, versions/diffs, real template signature/layout membership, slide count/size, same-layout titles, fonts, declared theme contrast, evidence-image aspect ratios and adaptation coverage, then fresh-exports LibreOffice PDF and Poppler PNGs. Read `verification.json` and `format-report.json`; every format check contains `required`, `measured` and `pass`.

For an additional independent format recomputation, use a new output filename:

```bash
python "$R/format_audit.py" --spec /app/output/revision-spec.json --deck /app/output/presentation.pptx --out /app/output --output /app/output/format-independent.json
```

Open representative `rendered/slide-NNN.png` files and every changed view. Inspect the entire deck's typography, title/body alignment, margins, footer/page numbers, text overflow, source-figure identity/full caption/legibility, aspect ratio and target-template appearance. Record concrete observations and file names under `visual_review` in `result.json`; technical checks are not scientific or aesthetic certification. Correct issues in a new immutable revision and rerun fresh verification.

## 5. Finalize the actual Harbor result

Preserve real `case_id`, sources, adaptation lineage if applicable, current revision, uncertainty, visual review and changes, then run:

```bash
python "$R/harbor_case.py" finalize --case /input/case.json --task /input/task.md --output-dir /app/output
```

Every original dynamic `output_contract` field must bind to an actual artifact or structured result. Normal outputs include editable PPTX, archived source/target manifest, evidence/page gold, format report, immutable versions, per-page diff/history, fresh PDF/PNGs, verification/render records and `result.json`. Missing fields remain `null` with `partial`; missing verification/rendering or unresolved materials are never complete success.

## Failure boundaries

Reject or report ambiguous/damaged inputs, missing source/target files, incomplete migration ledger, wrong preconditions, unavailable explicit fonts, unverifiable evidence, invalid bboxes, text overflow, occupied/out-of-slide geometry, stretched evidence figures, template drift and export failures. Keep earlier delivered bytes unchanged. OCR/scanned PDFs, rotated-page clips, group-internal editing, native chart/SmartArt/table rewriting, arbitrary legacy binary PPT, complete paragraph/list-style inheritance solving and glyph-by-glyph PDF-to-shape font attribution are outside the tested interface; do not pretend otherwise.
