---
name: weekly-skill
description: "Adapt an academic starting deck and/or paper into a real PowerPoint template with editable placeholders, content-preserving images and native charts, exact source evidence, speaker notes, fresh PDF/PNG rendering, structured verification, and dynamic Harbor output-contract results."
---

# Academic PPT template and format adaptation

Use only the actual `/input/case.json`, `/input/task.md`, attached PDF, target template and starting deck. Work under `/app/work`; deliver under `/app/output`. The production helpers use the Python standard library plus installed Poppler/LibreOffice/font discovery. Do not install packages or assume third-party libraries.

## Fast path (use this first, one case at a time)

```bash
SK=/skills/weekly-skill
python "$SK/resources/prepare_case.py" --case /input/case.json --task /input/task.md --work /app/work --out /app/output
```

This single command:

1. Inspects the real inputs, archives original source/target/starting bytes under `/app/work/sources`, and immediately writes an honest early skeleton `/app/output/result.json` (`partial`/`incomplete`).
2. Resolves official constraints from `case.json`/`task.md` and records provenance/uncertainty in `/app/work/pages.json` (`official_sources`, `uncertainty`).
3. Creates an editable draft:
   - When a real starting deck contains text, it adapts the old-deck content into the target template's real layouts/placeholders (trimmed only to the exact layout capacity), maps `from_source_slide` / merged old slides, extracts real images and native charts, and locates exact PDF-page quotes for evidence.
   - Otherwise it extracts an honest source-PDF draft.
   - It preserves native chart XML/workbook parts and explains image aspect contain-fits; real missing roles remain explicit rather than fabricated.
4. Builds the deck against the target template, verifies evidence/layout/fonts/aspect ratios, clears target-template sample slides through explicit intermediate revisions when needed, renders fresh PDF/PNGs, produces the structured automated visual record, and finalizes `/app/output/result.json`.

Inspect `/app/work/pages.json`, `/app/work/build-report.json`, `/app/output/verification.json`, `/app/output/format-report.json`, `/app/output/page-gold.json`, `/app/output/visual-review.json`, `/app/output/result.json`, and the actual rendered `rendered/slide-NNN.png` files. The draft is an extractive starting point, not a finished narrative.

## Curate only what the case needs

Read the actual source pages and figure captions before editing. Edit `/app/work/pages.json` (schema `academic-ppt-pages/1`). Exact official keys/count/language/audience/time override defaults.

- Top level: `source_pdf`, `starting_deck`, `target_template`, `official` (`audience`, `language`, `time_minutes`, `target_slide_count`), `font_policy`, `format_policy`, `pages`.
- Each page: `id`, `title`, `claim`, `bullets` (1–8 concise editable lines; empty allowed only for deliberate visual/fallback pages), `notes` (distinct presenter guidance/transition; never duplicate visible text), `scientific` (`true` only when evidence covers every displayed/spoken number), `evidence` (`[{"page":N,"kind":"text","verbatim_quote":"exact contiguous source text"}]`), `layout` (real target layout name or index/selector), `from_source_slide` (old slide index when adapting), `merged_source_slides`, `images`, `charts`.
- Scientific evidence must be copied contiguously from the real PDF page; every displayed/spoken number and unit must occur in a cited quote. Keep signs, precision and conditions. Do not invent quotes, figures, charts or slide counts.
- For old-deck adaptation keep the old slide's scientific content and title where accurate; use `from_source_slide` for direct mappings and `merged_source_slides` for explicitly merged old pages. Omitted old slides must remain explicit in the adaptation ledger.
- Image entry: `{"image_path":"/app/work/deck-assets/...png","rect_in":[l,t,w,h],"source_aspect_ratio":...,"source":{...}}`. Chart entry: `{"source_deck":"...pptx","source_slide_index":2,"source_shape_id":5,"rect_in":[l,t,w,h],"source":{...}}`. The builder contain-fits both and verifies real bytes/parts.
- If an official `output_contract` field has no verified automatic value, write `/app/work/contract_values.json` as `{"values":{"exact_key":verified_value}}` or pass `--contract-values PATH`. Never guess unknown semantics.

Rebuild after edits (transactional; old output lineage is preserved under `/app/work/iterations/`):

```bash
python "$SK/resources/build_pages.py" --pages /app/work/pages.json --work /app/work --out /app/output --case /input/case.json --task /input/task.md --replace
```

`build_pages.py` writes an immutable revision, independent `verification.json` + fresh LibreOffice PDF/Poppler PNGs, `page-gold.json`, metadata/evidence/diff/history, derived contract-support reports (`timing.json`, `claim-evidence.json`, `citation-audit.json`, `preservation.json`, `geometry-report.json`, `chart-assets.json`, `run-log.json`, `comparison.json`, `source-index.json`), automated visual review and final `result.json`. Exit `0` means the final verification/render/visual/contract status is `passed`; otherwise read `verification.json` and fix the named issue.

## Review and final status

Open every final `rendered/slide-NNN.png` (or at least every changed page plus the cover, densest content page, figure/chart page and final page). Check clipping, title/body margins, CJK/math glyphs, figure/chart aspect and captions, footer/page numbers and theme appearance. Record an explicit review:

```bash
python "$SK/resources/harbor_case.py" review --case /input/case.json --task /input/task.md --output-dir /app/output --note "pages checked; state remaining limitations"
python "$SK/resources/harbor_case.py" finalize --case /input/case.json --task /input/task.md --output-dir /app/output
```

The automated visual record is technical only (`manual_visual_inspection:false`); do not claim manual inspection you did not perform. Keep `result.json` honest: `complete` only when actual editable PPTX, rendered PDF/PNGs, verification, hash-bound visual review and all required contract fields exist; missing inputs/verification/render remain `partial` with explicit `missing_information`/`uncertainty`.

## Rules and boundaries

- Target template masters/layouts/theme remain the package base; never rebuild them. Every slide must use a real target layout relationship and editable placeholders; if a chosen layout lacks a placeholder, the builder creates a recorded editable fallback with consistent geometry.
- Preserve template sample removal through explicit revisions; never silently reflow or change official page counts. Intermediate template clearing revisions are flagged in history, while the final deck must equal the official count.
- Use fixed readable sizes (`font_policy` default title 30 pt, body 20 pt, caption 18 pt); never enable `normAutofit`/`spAutoFit` or shrink to hide overflow. Shorten text instead. Declare font families only when the official format requires them.
- Native pictures are byte-identical to source; native charts keep chart/workbook parts and target-layout placement. Do not rasterize charts or paste whole-slide screenshots.
- Advanced low-level audit-fix workflow (`prepare_spec.py → revise_deck.py → verify_revision.py`) remains available for precise geometry repairs; use only when the fast `pages.json` edit cannot express a needed repair. `RUNTIME_SCHEMA.md` and `RUNTIME_NOTES.md` document its fields.
- Never edit `/app/output/presentation.pptx` or immutable `versions/` files manually. Report tool/input failures instead of hiding them; do not invent benchmark scores or scientific conclusions.
