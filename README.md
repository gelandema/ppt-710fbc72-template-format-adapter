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

`prepare_case.py` inspects/archives real inputs, writes an early honest partial `result.json`, resolves official constraints and roles, drafts `pages.json` from the actual starting deck (or source PDF when no text deck exists), extracts real image/native-chart assets, builds/verifies/render-checks the deck and binds the dynamic output contract. `build_pages.py --replace` transactionally preserves the old output lineage under `work/iterations/`, rebuilds from curated `pages.json`, verifies and renders fresh PDF/PNGs, writes derived contract-support reports and finalizes `result.json`.

## Implemented capabilities

- Real OOXML slide/master/layout/theme inheritance with protected template bytes, placeholder mapping, editable fallback text boxes and native notes, without `python-pptx` at runtime.
- Old starting-deck content adaptation into target layouts: title/body migration, capacity-only trimming, speaker-notes preservation, `from_source_slide`/merged-source ledger, byte-identical image migration and native chart graphicFrame + chart/workbook part copying.
- Target templates with sample slides are cleared through explicit intermediate `delete_slide` revisions (flagged in history) while masters/layouts/theme remain untouched; final deck must equal the official count.
- Source PDF exact page-quote evidence with numeric/unit validation; figure evidence uses true 300-DPI clips and native aspect checks.
- Fresh LibreOffice PDF and Poppler PNG rendering, independent verification/format audit, sampled automated visual record (technical only; manual inspection is never fabricated).
- Dynamic output-contract mapping for arbitrary fields plus derived structured reports (`timing.json`, `claim-evidence.json`, `citation-audit.json`, `preservation.json`, `geometry-report.json`, `chart-assets.json`, `run-log.json`, `comparison.json`, `source-index.json`); unresolved fields stay explicit and produce honest `partial`.
- Immutable revision history, per-page diffs, adaptation lineage inherited across revisions and unavailable-tool/input failures remain non-pass.

## Verification status

The original low-level baseline passed **66/66 tests** (28 positive, 38 negative) on 2026-12-15; that run predates the v2 fast-workflow/chart/template-clearing changes. After the v2 changes, targeted local validations passed: core module compilation, `harbor_case.py selftest`, and synthetic end-to-end runs for plain adaptation, image preservation, native chart preservation, fixed-count merging, and clearing a target template with two sample slides. The full legacy suite was not re-run after the v2 changes; see `TEST_RESULTS.md` for the exact evidence and limits. No official benchmark score is claimed.

Known limits include scanned/OCR-only sources, rotated-page clips, group-internal edits, SmartArt/table rewriting, legacy binary PPT, full paragraph/list-style inheritance solving and glyph-level PDF-to-shape font attribution. Geometry/hash/render checks do not replace scientific or aesthetic review.
