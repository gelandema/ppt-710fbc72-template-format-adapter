---
name: weekly-skill
description: "Adapt an academic starting deck and/or paper into a real PowerPoint template with editable placeholders, content-preserving images and native charts, exact source evidence, speaker notes, fresh PDF/PNG rendering, structured verification, and dynamic Harbor output-contract results. Completion requires Agent curation plus an every-page visual review."
---

# Academic PPT template and format adaptation

Use only the actual `/input/case.json`, `/input/task.md`, attached PDF, target template and starting deck. Work under `/app/work`; deliver under `/app/output`. Production helpers use the Python standard library plus installed Poppler/LibreOffice/font discovery. Do not install packages or assume third-party libraries. Handle **one case only** per run.

**Completion definition (enforced in code):** `result.json` becomes `passed/complete` only when ALL hold: independent verification passed; editable PPTX + fresh PDF/PNGs exist; `pages.json` is curated (`draft=false`, zero `needs_source_review` flags); an Agent visual review with `manual_visual_inspection=true`, `all_pages_opened=true` and matching deck/PDF hashes exists; every dynamic contract field is resolved. An auto draft plus automated rendering is always only `partial`.

## Workflow

1. **Prepare (draft only, no auto build).**
   ```bash
   SK=/skills/weekly-skill
   python "$SK/resources/prepare_case.py" --case /input/case.json --task /input/task.md --work /app/work --out /app/output
   ```
   This inspects/archives the real inputs, writes an early honest `partial` `result.json`, resolves official audience/language/time/slide-count (Chinese cues like `8 分钟`/`中文` supported), chooses real target layouts, drafts `/app/work/pages.json` from the actual starting deck (or source PDF when no text deck exists), extracts byte-identical images and native chart assets, and binds exact PDF-page evidence. Every drafted page carries `needs_source_review:true`; `agent_next` in the payload repeats these obligations. Preparation is not completion.

2. **Curate `pages.json` against the actual sources.** Read the real PDF pages/figure captions and the starting deck. Establish the research-question → methods → results → limitations → conclusion main line and cover required page types (cover/methods/results/conclusion etc.). Keep one bounded `claim` and at most five concise bullets per page. Every `evidence` entry must be a contiguous quote from the cited PDF page; every displayed/spoken number, unit, comparison and figure label must occur in matched evidence (sign/precision/conditions preserved). Do not invent quotes, figures or page counts. When you have actually checked a page, set `needs_source_review:false`; after curating the whole deck set top-level `draft:false`.
   - Old-deck mappings: `from_source_slide` for direct mappings, `merged_source_slides` for explicitly merged pages; `content_mode:"keep"` only when the old science survived verbatim, otherwise `"edit"`. Merged pages are never single-source keep pages.
   - `images`: `{"image_path":..., "rect_in":[l,t,w,h], "source_aspect_ratio":...}`; `charts`: `{"source_deck":..., "source_slide_index":N, "source_shape_id":ID, "rect_in":[...]}`. Both are contain-fitted; charts keep native chart/workbook parts.
   - Unknown dynamic `output_contract` fields: write `/app/work/contract_values.json` as `{"values":{"exact_key":verified_value}}`; never guess semantics.

3. **Build/render once.**
   ```bash
   python "$SK/resources/build_pages.py" --pages /app/work/pages.json --work /app/work --out /app/output --case /input/case.json --task /input/task.md --replace
   ```
   Transactional rebuild (old lineage preserved under `work/iterations/`): real target master/layout/theme base, editable placeholders, recorded editable fallbacks for missing or zero-geometry placeholders, layout-uniform title/asset geometry, explicit flagged intermediate `delete_slide` revisions for target-template sample slides, immutable revisions/diffs/gold, independent verification, fresh LibreOffice PDF + Poppler PNGs, `curation-report.json`, derived contract-support reports, automated technical render audit and `result.json`. Repair any failed evidence/overflow/inheritance/geometry/export issue in `pages.json` and rebuild only as needed. After this step the result is still `partial` until step 4.

4. **Open EVERY final `rendered/slide-NNN.png`** (plus notes/placeholders when useful): clipping, overflow, tiny text, CJK/math glyphs, image/chart aspect and captions, figure/number agreement with the source, footer/page numbers, theme appearance. Then record the review and re-finalize:
   ```bash
   python "$SK/resources/harbor_case.py" review --case /input/case.json --task /input/task.md --output-dir /app/output \
     --note "which pages were opened and what was checked; state remaining limitations" \
     --reviewed-file slide-001.png --reviewed-file slide-002.png   # ... one per rendered page
   python "$SK/resources/harbor_case.py" finalize --case /input/case.json --task /input/task.md --output-dir /app/output
   ```
   Reviewing only a subset downgrades to `issues_found`; `finalize` recomputes hashes and re-checks the gates. Never claim inspection you did not perform — an unreviewed deck stays `partial` with `pipeline_status=awaiting_agent_visual_review`.

5. **Final inspection.** Read `result.json`, `verification.json`, `format-report.json`, `page-gold.json`, `curation-report.json`, `visual-review.json`, `chart-assets.json` and `run-log.json`. Deliver the editable PPTX, rendered PDF/PNGs and all contract-required files with honest `missing_information`/`uncertainty` for anything unresolved.

## Failure modes

| Symptom | Required action |
|---|---|
| Missing/unreadable source, template or contract | Record `missing_information`; stay `partial`/`blocked`, never fabricate |
| Sparse/scanned PDF | Restrict claims, record uncertainty; no invented OCR content |
| Layout lacks a placeholder, or inherited placeholder has zero geometry | Recorded editable fallback text box / fallback geometry is created and logged in `fallback_placeholders`; verify it visually |
| Text overflows fixed box | Shorten/redistribute within the fixed count; never enable `normAutofit`/`spAutoFit` or silent shrink |
| Template contains sample slides | Explicit flagged intermediate `delete_slide` revisions clear them; final count must equal official count |
| Title would overlap an image/chart region | Title height is reduced uniformly for every slide sharing that layout (batch consistency) |
| Evidence quote/number not on cited page | Reject or mark `scientific:false`; no conversion/rounding invention |
| Export/font/render failure | Keep editable PPTX and exact error; remain incomplete |
| Unknown contract key | Verified `contract_values.json` value, else name the missing information |

## Budget

900 seconds and 64 model requests per case. Prepare once, curate once, build once; stop new work by 700 s and reserve at least 180 s for export and every-page review. Save honest partial artifacts early.

## Advanced path

The low-level hand-authored workflow (`inspect_materials.py` → `prepare_spec.py` → `revise_deck.py` → `verify_revision.py` → `harbor_case.py finalize`) remains available for precise geometry repairs and is Agent-authored by definition (no curation report); the every-page visual review gate still applies. `RUNTIME_SCHEMA.md` and `RUNTIME_NOTES.md` document its fields.
