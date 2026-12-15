# Academic PPT template and format adapter

Harbor Skill resources for `ppt-710fbc72`. The formal production scripts use only Python's standard library and local modules. Poppler, LibreOffice and fontconfig/SFNT font discovery are measured system capabilities, not Python package assumptions. Synthetic fixtures and read-only foreign readers in tests are not formal-case answers.

## Documents

- `SKILL.md`: authoritative Agent workflow and failure boundaries.
- `RUNTIME_SCHEMA.md`: inspection → Plan → hash-bound revision spec, evidence and general operations.
- `RUNTIME_NOTES.md`: font/format policy, old-deck→target adaptation ledger, geometry operations and standalone format audit.
- `TEST_RESULTS.md`: real test counts, measurements and limitations; no official score claims.
- `examples/`: synthetic schema examples only.

## Runtime sequence

```bash
R=/skills/weekly-skill/resources
python "$R/inspect_materials.py" --case /input/case.json --task /input/task.md --input-dir /input --out /app/work/inspection
python "$R/archive_sources.py" --inventory /app/work/inspection --out /app/output/sources
python "$R/prepare_spec.py" --plan /app/work/plan-v001.json --inventory /app/work/inspection --output-dir /app/output --out /app/work/v001.spec.json
python "$R/revise_deck.py" --spec /app/work/v001.spec.json --out /app/output
python "$R/verify_revision.py" --spec /app/output/revision-spec.json --deck /app/output/presentation.pptx --out /app/output --render-mode fresh
python "$R/harbor_case.py" finalize --case /input/case.json --task /input/task.md --output-dir /app/output
```

`prepare_spec.py` requires an Agent-authored Plan and never supplies scientific claims. `revise_deck.py` commits a partial revision; only fresh `verify_revision.py` plus actual visual inspection can support final delivery. Later revisions always use the current presentation and validated history tip.

## Implemented adaptation capabilities

- Real OOXML slide/master/layout/theme inheritance, protected template bytes, placeholders and notes, without `python-pptx`.
- Source PDF quote/number/unit/bbox evidence, true 300-DPI figure clips, editable text and non-target scope guards.
- Old starting deck → distinct target template lineage: target is the OOXML base, every old page is mapped or explicitly excluded, source/target/page hashes are independently recomputed and inherited.
- Explicit `set_shape_geometry`: safe title/body/picture rectangles inside the real slide, occupied-shape collision checks, no footer edits, no text/style changes, and mandatory evidence-figure aspect preservation.
- Actual OOXML/system/PDF-rendered font evidence; missing/substituted explicit fonts fail rather than being renamed as satisfied.
- Real theme colors and WCAG measurements for declared pairs; native/display image aspect ratios; same-layout title geometry and whole-deck format summaries.
- Immutable PPTX/spec/revision/diff/gold versions, restore-as-new-revision, dynamic output-contract binding and honest partials.

## Fresh verification

```powershell
python tests\run_full_suite.py --out work\inspection\NEW-EMPTY-DIRECTORY
```

The final independent run passed **66/66: 28 positive, 38 negative**, with 13 production resources passing AST standard-library checks. Tests run production CLIs with third-party imports poisoned, create real PPTX/PDF/PNG, and use `python-pptx` only for fixture generation or read-only cross-opening. See `TEST_RESULTS.md` for evidence and boundaries.

Known limits include scanned/OCR-only sources, rotated clips, group-internal edits, native chart/SmartArt/table rewriting, legacy binary PPT, full paragraph/list-style inheritance solving and glyph-level PDF-to-shape font attribution. Geometry/hash/render checks do not replace scientific or aesthetic review.
