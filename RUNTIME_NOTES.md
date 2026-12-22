# RUNTIME_NOTES — template format adapter

## Production dependency boundary

Everything in `resources/` remains Python standard library plus local modules. `python-pptx`, PyMuPDF and Pillow are test-only fixture/foreign-reader tools; formal CLI tests run with their imports poisoned.

LibreOffice, Poppler and fontconfig are discovered as system tools. LibreOffice/Poppler absence is never rendering success. Font discovery uses `fc-list` and `fc-match` through `shutil.which`; if `fc-list` is unavailable, the fallback is a stdlib SFNT `name` table scan of actual system TTF/OTF/TTC files. An `fc-match` fallback alone never proves availability.

## Font editing semantics

`font_policy.font_family` and `font_policy.cjk_font_family` accept:

- `null`: preserve the target's cloned run properties and normal master/layout/theme inheritance; do not write or remove font family nodes.
- A nonempty string: on **edited target runs only**, write a real `a:latin` for `font_family` and a real `a:ea` for `cjk_font_family`.

There is no deck-wide beautification or implicit Arial default. Empty/non-string explicit family values are rejected. Existing fixed font-size minima and local no-autofit behavior remain in force. Inherited placeholder geometry materialization preserves all four resolved bbox values when only one coordinate is overridden.

## `format_policy` schema

`format_policy` is an object and is inherited by later revisions unless explicitly updated. Supported fields:

```json
{
  "uniform_title_geometry": true,
  "required_font_families": ["Arial", "Times New Roman"],
  "required_contrast_pairs": [
    ["dk1", "lt1"],
    {"text": "#222222", "background": "lt1", "minimum_contrast_ratio": 4.5}
  ],
  "minimum_contrast_ratio": 4.5,
  "max_image_aspect_ratio_error": 0.002
}
```

Details:

- `uniform_title_geometry`: default `true`. Within each real `layout_partname`, multiple resolved title-placeholder bboxes must be identical. Title and body positions are recorded per slide even when no failure applies. No title means no title-completeness claim.
- `required_font_families`: optional string/list, or an object. Object keys `latin`/`font_family` select Latin scope; `cjk`/`ea`/`east_asian` select East Asian scope; other keys are general required-family records. `font_policy.font_family` and `cjk_font_family` are also explicit requirements.
- Explicit fonts require (a) actual target-run declaration or recorded theme inheritance, (b) exact system family availability, and (c) matching actual rendered-font evidence. Missing/substituted/fallback fonts fail. With no explicit family requirement, actual run/theme/rendered fonts are inventory only.
- Rendered-font matching strips subset prefixes and common style/PostScript suffixes only for comparison; raw values are retained. Liberation Sans, DejaVu Sans, etc. are not aliases for Arial.
- `required_contrast_pairs`: absent means theme colors are recorded but no all-slide contrast pass is claimed. A single `["dk1","lt1"]` or a list of pairs/objects is accepted. Tokens may be theme scheme names or six-digit sRGB values. `sysClr` uses its real `lastClr`.
- `minimum_contrast_ratio`: default `4.5`; an individual pair may override it. Ratios use WCAG sRGB relative luminance. This is a theme-pair measurement, not pixel-by-pixel slide contrast certification.
- `max_image_aspect_ratio_error`: default `0.002`, calculated as `abs(display_aspect-source_aspect)/source_aspect`. For page-gold `figure_evidence`, actual PNG IHDR dimensions and display `a:xfrm` are measured. `a:srcRect` l/t/r/b fractions are recorded and applied to native dimensions before comparison. Invalid/unmeasurable evidence images fail rather than being guessed.
- All slide `p:pic` objects are inventoried. Only evidence-bound figures fail aspect checks by default; decorative/template pictures are not condemned without a target/policy basis.
- Optional official `slide_size_emu`, or `slide_width_emu` plus `slide_height_emu`, is enforced when present. Original template size and `official.target_slide_count` are always checked.

## Explicit shape geometry operations

`set_shape_geometry` repairs a real title/body/picture bbox without implicitly rewriting content or template parts:

```json
{"op":"set_shape_geometry","slide_index":2,"target":{"shape_id":4,"name":"Title 1"},"rect_in":[0.5,0.3,9.0,1.25],"reason":"align title/body to the actual layout-safe region"}
```

- `prepare_spec.py` resolves only an actual current-base slide and an unambiguous `shape_id`/exact `name`. It injects the measured `expected_shape_hash`, `expected_text` and `expected_bbox_emu`; supplied contradictory values are rejected. `revise_deck.py` independently resolves the target and checks the same preconditions.
- `rect_in` contains four finite positive inch values. The realized EMU rectangle must have positive extents and remain completely inside the actual slide. FOOTER, slide-number, header and date placeholders are forbidden targets.
- The stdlib shape `left/top/width/height` setters realize exactly the validated rectangle. Materializing inherited placeholder `a:xfrm` preserves the resolved transform's other attributes/children, including rotation/flips/extensions. No text, run/font/style, image, rotation, master/layout/theme or non-target shape change is permitted.
- A target may overlap its own old region, but not another nonempty text shape or any picture. Rectangle intersection ignores at most **1270 EMU = 0.1 pt** on each axis for rounding-level edge contact; larger area overlap is rejected. Empty text placeholders do not block geometry.
- When the target is bound in `page-gold.json:figure_evidence`, its native PNG IHDR and actual `a:srcRect` determine source aspect. Realized display-aspect relative error must be at most `format_policy.max_image_aspect_ratio_error` (default `0.002`). Unmeasurable or stretched evidence figures reject during revise with no commit; unbound decorative pictures do not acquire a scientific-figure requirement. The corresponding gold `display_bbox_emu` is updated.
- `changes.permissions.geometry_shapes` lists only explicit stable slide/shape targets. Candidate and independent verification compare all non-geometry semantics and geometry-invariant target XML, so geometry permission is not a blanket style waiver. `audit_applied_ops` checks the real after rect, unchanged target text/hashes, operation realization and evidence-gold bbox. Before/after rect and realization records remain in `revision.json`, `result.json` and `slide-diff.json`; ordinary per-page semantic diffs remain intact.
- Distinct shapes may be batched in one geometry revision. Do not combine text and geometry on the same shape: prepare/revise reject the stale/precondition-consuming combination rather than simulating a post-edit hash. Geometry changes the visible slide hash, so a later same-page `set_notes`/`insert_figure` needs a new revision/hash; same-page notes before geometry remain valid. Prefer a pure geometry batch, or finish content first and use a separate geometry revision.

## Optional `plan.adaptation` schema and migration identity

When `adaptation` is absent, preparation/revision behavior is unchanged. When present, it is an object with exactly these four plan fields (`source_text_sha256` is optional per map entry):

```json
{
  "source_starting_deck": {"role": "starting_deck"},
  "target_template": {"role": "template"},
  "page_map": [
    {
      "source_slide_index": 1,
      "target_slide_index": 1,
      "reason": "Agent-authored migration reason",
      "source_text_sha256": "optional 64-character SHA-256 precondition"
    }
  ],
  "excluded_source_slides": [
    {"slide_index": 2, "reason": "Agent-authored exclusion reason"}
  ]
}
```

Either deck selector may instead be an exact inventoried path string. `prepare_spec.py` calls the same real `resolve_selection` used for other inputs, including case-bound role resolution, actual-path inventory membership and fresh SHA-256 measurement. Multiple role candidates are rejected; filename hints never choose a candidate. A formal spec consumed directly by `revise_deck.py` must instead contain resolved `{"path":"...","sha256":"..."}` objects, not roles.

Rules:

- `page_map` and `excluded_source_slides` are both required explicit arrays; the excluded array may be empty. Every real source slide index must occur exactly once across the two arrays. Duplicate map entries, duplicate exclusions, map/exclude overlap, non-real indices and omissions fail before spec output.
- Every target index is 1-based, unique and inside `1..official.target_slide_count`. Target pages need not all be mapped: `coverage.unmapped_target_slide_indices` records any remainder, and explicit revision operations still govern their content. The official target count itself never changes.
- On the first adapted revision, `base_deck` path **and** SHA-256 must equal the resolved target template. The old starting deck cannot remain the base and silently supply its master/layout/theme. Source and target must be different actual files; use an ordinary non-adaptation revision for same-deck editing.
- On later revisions, the normal current-history rule still requires `base_deck=OUT/presentation.pptx`. The immutable `versions/v001.spec.json` base remains the target template. Omitting `plan.adaptation` inherits the exact current validated revision value after fresh source/target/hash/page-ledger recomputation. Reproviding it is allowed only if the recomputed canonical value is identical; changing source, target, maps, exclusions, reasons, hashes or coverage is rejected by both prepare and revise. Adaptation cannot be introduced midway through a previously unadapted lineage, and `null` is not a removal mechanism.
- Prepared `spec.adaptation` uses `schema="deck-adaptation/1"` and records resolved source/target path+SHA-256, canonical sorted map/exclusions, and a `deck-adaptation-coverage/1` manifest with every real source slide ID/index, mapped/excluded status, target index, per-page source text hash and target coverage. The mapping sidecar additionally records full source/target `resolve_selection` evidence, inheritance mode and first-base/target identity.
- `revise_deck.py` independently recomputes the same value and saves it in the frozen revision spec, `revision.json` and `result.json`, including inherited later revisions. `archive_sources.py` is unchanged: it still archives every real inspected starting/template/PDF byte stream and compares original/copy hashes.

### `source_text_sha256` algorithm and scope

For each mapped page, prepare fills the measured hash when the Agent omitted it. A supplied value must equal the fresh measurement or prepare/revise rejects it. The hash is `revision_core.object_hash` of:

```json
{"schema":"visible-shape-text/1","texts":["normalized text in actual shape order"]}
```

That is SHA-256 over UTF-8 canonical JSON with `ensure_ascii=False`, sorted keys and separators `(',', ':')`. `texts` contains nonempty, non-hidden text-frame shapes in actual source-slide shape order. Each value is NFKC-normalized, soft hyphens are removed, and whitespace runs are collapsed and trimmed (`revision_core.norm`). Notes and empty text frames are excluded. The same recomputation occurs during revise and standalone/integrated format audit.

This hash records **source migration identity only**. It does not assert that authored/migrated target text remains identical to source text, and it is not scientific-content validation. Scientific claims, numbers and units remain subject to the original PDF evidence checks. Page maps also do not perform content migration by themselves; explicit operations remain responsible for authoring.

## Integrated and standalone audits

`verify_revision.py` writes `render-result.json` first, then runs the format audit, merges its issues before computing total verification status, and writes:

- `format-report.json`
- `verification.json` with `format_report` and `format_all_pass`
- `result.json` with `format_report="format-report.json"`
- expanded real `checks_performed` entries

Standalone recomputation:

```powershell
python resources\format_audit.py `
  --spec OUT\revision-spec.json `
  --deck OUT\presentation.pptx `
  --out OUT `
  --output REPORT.json
```

Exit codes: 0 = all checks pass; 1 = completed with nonpass; 2 = could not complete or refused overwrite. `REPORT.json` must not already exist; standalone mode never overwrites the integrated report or an earlier independent report.

The auditor prefers `OUT/versions/v001.spec.json` and its first real `base_deck`. Without that immutable first spec, it uses the current spec base and records the selection explicitly. It compares original master/layout/theme XML SHA-256 values, verifies every current slide layout belongs to the target package, and checks fixed slide size/count. For adaptation it independently reopens the real source/target, recomputes both file hashes and every source text hash, checks first-base/target path+hash identity, and reconstructs source coverage and target indices rather than trusting the frozen manifest.

If current `render-result.json` is present, its deck/PDF hashes must match. Where `pdffonts` is available, the standalone auditor invokes it again per page; otherwise the report identifies any fallback to recorded render-result evidence rather than claiming a fresh recomputation.

## Report contract and remaining limits

`format-report.json` has `schema="format-audit/1"`, `checks`, `issues`, and `all_pass`. Every check has `required`, `measured`, and boolean `pass`; `all_pass` is the AND of all check passes. Checks cover:

1. template signature;
2. real layout membership;
3. slide size/count;
4. same-layout title geometry;
5. current render evidence identity;
6. fonts;
7. theme contrast;
8. evidence-image aspect ratio;
9. adaptation source/target real hashes, target-base identity, complete source-page ledger, target-index range/uniqueness and source-text identity. With no adaptation anywhere in spec/revision, this check is `required.status=not_requested`, `measured.status=not_requested`, `pass=true`; it never creates an unrequested failure.

`output_format_summary.slides` records each slide's layout, title/body bboxes, pictures and actual PDF/PNG/font summary. This is not a description-only placeholder.

Remaining boundaries:

- Theme fallback is an explicit observation, not a complete resolver for every paragraph/list-style inheritance combination. Explicit production font edits are directly inspectable on the target runs.
- PDF font inventories prove actual raw font presence per page/deck, not a glyph-by-glyph attribution to each shape; target OOXML declarations and rendered evidence are therefore both retained.
- SFNT fallback discovery covers local TTF/OTF/TTC files, not every possible font packaging format. Explicit requirements fail when availability/rendering cannot be established.
- Theme contrast pairs do not certify every text/background combination on every slide.
- Adapted lineages require the resolved original source starting deck and target template to remain available and hash-identical for later prepare/revise/audit. The source archive preserves independent bytes but does not silently rebind paths.
- Geometry, hashes, migration identity, font inventories and pixel decodes do not replace human aesthetic/scientific review. No official score is asserted.

Run the complete fresh suite with:

```powershell
python tests\run_full_suite.py --out work\inspection\NEW-EMPTY-DIRECTORY
```

The legacy verified run was `work/inspection/format-run-04` (66/66: 27 original + 16 helper + 12 format + 5 adaptation + 6 geometry; 28 positive and 38 negative) on 2026-12-15, before the v2 workflow changes. It was not re-run as a full suite after v2; see `TEST_RESULTS.md` for the later targeted synthetic validations.

## v2 fast workflow and derived reports

- `prepare_case.py` is now the default entry: inspect/archive → early partial `result.json` → role/official resolution → `pages.json` draft → build/verify/render → finalize. `build_pages.py --replace` rebuilds from curated `pages.json` and preserves old output under `work/iterations/`.
- `pages.json` page fields: `id`, `title`, `claim`, `bullets`, `notes`, `scientific`, `evidence`, `layout`, `from_source_slide`, `merged_source_slides`, `images`, `charts`. Old-deck drafts preserve old titles/body/notes where possible, trim only to layout capacity, attach byte-identical images and copy native standard DrawingML charts with chart/workbook parts.
- Target templates containing sample slides are cleared through explicit single-operation `delete_slide` intermediate revisions marked `intermediate_template_clearing`; final revisions must hit the official count. Verification allows only flagged intermediate clearing counts below target and still requires exact final count.
- `harbor_case.py finalize` derives factual support reports (`timing.json`, `claim-evidence.json`, `citation-audit.json`, `preservation.json`, `geometry-report.json`, `chart-assets.json`, `run-log.json`, `comparison.json`, `source-index.json`) from actual outputs and maps common dynamic contract field aliases. `timing.json` is an even allocation of official duration (planning estimate, not measured speaking time). Arbitrary/unknown fields still require verified `work/contract_values.json` or remain unresolved/partial.
- Automated visual review samples rendered PNG pixels and records technical checks only (`manual_visual_inspection:false`); an Agent can overwrite it through `harbor_case.py review --note ...` and re-finalize. It is not a scientific or aesthetic certification.
- Known v2 boundaries: standard DrawingML chart copy only (no data rewriting/SmartArt/table import), old-deck evidence matching requires exact numeric tokens in PDF page text, and template clearing lineage is intentionally visible as multiple history entries.

## v4 direct source-slide import

- For an unmerged `add_slide`, `source_deck` + 1-based `source_slide_index` activates direct import; `content_mode` is `keep` or `edit`. Keep verifies final title/bullets against the actual source slide, while edit imports before replacing final text.
- The target template remains the package base. Source slide layout relationships alone are rebound to the selected target layout. Other relationship IDs and dependent payload bytes are retained; `revision.json → applied_operations[].imported_source_slide` records placeholder mappings, copied-part source/target hashes, fallbacks and contain scaling.
- Unmapped source placeholders become ordinary editable shapes with materialized source geometry. Mapped placeholders inherit target geometry. Different slide sizes use uniform contain scaling for unmapped objects.
- Imported chart assets are included in page gold and `chart-assets.json`. Source-deck images/charts already imported with a slide are not inserted a second time; additional external visuals may still be inserted explicitly.
- Merged pages do not use direct import and must not claim complete native chart/SmartArt preservation. The render-text check may use a shape-bbox PDF clip to avoid false missing-text failures caused by neighboring chart titles interleaving wrapped lines.

## v3 completion gates and real-template handling

- `prepare_case.py` defaults to draft-only (`--build` opts into immediate build). Draft pages carry `needs_source_review:true` and the payload includes `agent_next` plus a 900/700/180-second budget policy.
- `build_pages.py` writes `curation-report.json`; `finalize` requires `draft=false` and zero unresolved pages for the auto-draft workflow (hand-authored low-level plans are `not_requested`).
- `complete` also requires an Agent visual review: `status=agent_reviewed_pass`, `manual_visual_inspection=true`, `all_pages_opened=true`, reviewed-file set equal to the rendered PNG set, and matching deck/PDF SHA-256. Automated `technical_pass` alone yields `partial` (`pipeline_status=awaiting_agent_visual_review`). `harbor_case.py review` without `--auto` is now the manual hash-bound path; a subset review downgrades to `issues_found`.
- Old-deck extraction preserves per-paragraph bullets; title/claim dedupe, CJK claim thresholds and CJK/no-whitespace trimming are applied at draft time; bullet-free pages render their claim as the body paragraph.
- Zero-geometry inherited placeholders receive recorded editable fallback geometry (`fallback_placeholders` in revision/gold); zero-size template-native date/footer/slide-number chrome is skipped by bounds checks only when empty/unedited; title-vs-asset avoidance is precomputed per layout and applied uniformly to all slides sharing that layout.
