# Academic PPT template and format adapter

Harbor Skill resources for `ppt-710fbc72`. Production scripts use only the Python standard library and local modules; Poppler, LibreOffice and system font discovery are measured runtime capabilities, not Python package assumptions. Synthetic fixtures are software interface tests, not answers to any fixed benchmark case.

## Documents

- `SKILL.md`: authoritative Agent workflow, fast `prepare_case.py → pages.json → build_pages.py` path, review/finalize commands and failure boundaries.
- `RUNTIME_SCHEMA.md`: low-level inspection → plan → hash-bound revision spec, evidence and general operations (advanced repair path).
- `RUNTIME_NOTES.md`: font/format policy, old-deck → target adaptation ledger, geometry operations and standalone format audit.
- `TEST_RESULTS.md`: original 66-test baseline plus the later v2 workflow measurements; no official score claims.
- `examples/`: synthetic schema examples only.

## Fast runtime sequence

```bash
SK=/skills/weekly-skill
# 1) Prepare: draft pages.json only (no auto build), early partial result.json.
python "$SK/resources/prepare_case.py" --case /input/case.json --task /input/task.md --work /app/work --out /app/output
# 2) Curate pages.json against actual sources; set draft=false and clear needs_source_review per checked page.
# 3) Build + independent verification + fresh PDF/PNG (result stays partial until review).
python "$SK/resources/build_pages.py" --pages /app/work/pages.json --work /app/work --out /app/output --case /input/case.json --task /input/task.md --replace
# 4) Open EVERY rendered PNG, then record the hash-bound review and finalize.
python "$SK/resources/harbor_case.py" review --case /input/case.json --task /input/task.md --output-dir /app/output --note "pages checked; state scope" --reviewed-file slide-001.png  # one per rendered page
python "$SK/resources/harbor_case.py" finalize --case /input/case.json --task /input/task.md --output-dir /app/output
```

`result.json` reaches `passed/complete` only after Agent curation **and** an every-page hash-bound visual review; auto draft + auto render is always `partial` (see `SKILL.md` for the enforced completion definition).

`prepare_case.py` inspects/archives real inputs, writes an early honest partial `result.json`, resolves official constraints and roles, and drafts `pages.json` from the actual starting deck (or source PDF when no text deck exists). `build_pages.py --replace` now uses **source-bound direct import** for mapped old slides: it copies each editable slide tree plus dependent native payload parts, rebinds only the real target slide-layout relationship, remaps source placeholders by role/index, and verifies keep-page scientific text and copied-payload hashes. Only explicitly merged pages use disclosed text reconstruction. The transaction preserves old lineage under `work/iterations/`, verifies and renders fresh PDF/PNGs, writes derived contract-support reports and finalizes `result.json`.

## Implemented capabilities

- Real OOXML slide/master/layout/theme inheritance with protected template bytes, placeholder mapping, editable fallback text boxes and native notes, without `python-pptx` at runtime.
- Direct starting-slide import into target layouts: editable shape/group/table trees, pictures, native chart graphicFrames, chart XML/workbooks and other dependent parts retain payload bytes and relationship IDs; source placeholders inherit target geometry after role/index remapping; unmapped objects are not discarded. `keep` is enforced against actual source text, while `edit` imports first and then changes only final title/body content. Merged-page reconstruction limits are explicit.
- Target templates with sample slides are cleared through explicit intermediate `delete_slide` revisions (flagged in history) while masters/layouts/theme remain untouched; final deck must equal the official count.
- Source PDF exact page-quote evidence with numeric/unit validation; figure evidence uses true 300-DPI clips and native aspect checks.
- Fresh LibreOffice PDF and Poppler PNG rendering, independent verification/format audit, sampled automated visual record (technical only; manual inspection is never fabricated).
- Dynamic output-contract mapping for arbitrary fields plus derived structured reports (`timing.json`, `claim-evidence.json`, `citation-audit.json`, `preservation.json`, `geometry-report.json`, `chart-assets.json`, `run-log.json`, `comparison.json`, `source-index.json`); unresolved fields stay explicit and produce honest `partial`.
- Immutable revision history, per-page diffs, adaptation lineage inherited across revisions and unavailable-tool/input failures remain non-pass.

## Verification status

The current v4 source tree passed the full suite **66/66 (28 positive, 38 negative; all six subprocesses)** in `work/v8-full-suite7`, in addition to the four-page CJK direct-import case with actual every-page Agent review, native chart/workbook payload identity, template-sample clearing, all five completion-gate groups, and a negative keep-tamper case that must be rejected. The suite explicitly simulates the mandatory review gate and covers all 18 production resources. See `TEST_RESULTS.md` for exact evidence and limits. No official benchmark score is inferred from local tests.

Known limits include scanned/OCR-only sources, rotated-page clips, group-internal edits, SmartArt/table rewriting, legacy binary PPT, full paragraph/list-style inheritance solving and glyph-level PDF-to-shape font attribution. Geometry/hash/render checks do not replace scientific or aesthetic review.
