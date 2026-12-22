# TEST_RESULTS — ppt-710fbc72

## v4 source-bound direct-import edition (2026-12-22)

Scope: the main old-deck + separate-target-template path now imports the actual source slide tree instead of rebuilding every page from title/bullets. This is a new migration engine path inside the existing immutable-revision/verification framework, not a copied reference package.

**Implemented behavior**

- `resources/source_import.py` copies the editable slide XML and every non-layout internal dependency (media, charts, diagrams, workbooks/OLE etc.) with relationship IDs and source payload hashes; only the real target slide-layout relationship is rebound.
- Source placeholders are remapped by role/index to the selected target layout and lose direct geometry so target inheritance is real. Unmapped placeholders become ordinary editable shapes with materialized source geometry. Different page sizes use recorded uniform contain scaling for unmapped objects.
- `content_mode:keep` verifies every final title/bullet against the actual source slide text. `edit` imports first and then edits final title/body. Merged pages remain explicitly reconstructed and do not claim complete native-object preservation.
- Native charts imported with the slide are emitted into page gold and `chart-assets.json`; copied chart/workbook parts carry source/target SHA-256 and `payload_identical` records.
- Render verification now clips PDF text to the actual shape bbox when whole-page reading order interleaves a chart title between wrapped body lines. It still requires the full expected paragraph; it is not a missing-text waiver.

**Executed evidence**

1. `work/v8-cjk-paper/out-direct`: four-page Chinese starting deck + separate 11-layout target template. Build mode `direct_import_starting_slides_into_target_template`; independent verification passed; three keep pages verified against source text, cover imported then edited. Original chart/picture payload remained byte-identical and was not duplicated. The Agent actually opened all four final PNGs (source text boxes/chart retained, no clipping/CJK loss), recorded hash-bound review and finalized `passed/complete` (39 artifacts).
2. `work/v8-direct-chart4`: native chart graphicFrame + chart XML + embedded workbook preserved; chart/workbook source and target SHA-256 match, chart report present, verification passed, simulated every-page gate reached complete. Build mode is direct import.
3. `work/v8-direct-template4`: target template sample-slide clearing regression passed; two sample slides removed, final official count three, complete after gates.
4. `work/v8-direct-gated`: all five curation/visual-review gate groups passed after the engine change.
5. `work/v8-keep-negative-out`: deliberately altered keep bullet was rejected with `content_mode=keep but final title/bullet differs from the imported source slide`; no deck was accepted as preserved.
6. Module `py_compile` passes. The direct CJK case and chart case distinguish real Agent page inspection from driver-simulated gate completion; the latter tests the gate mechanism, not scientific review.
7. `work/v8-full-suite7`: the complete current suite passed **66/66 (28 positive, 38 negative)** with all six subprocesses returning zero (original, helper, format, adaptation, geometry and independent python-pptx crosscheck). Tests were updated to simulate the mandatory every-page review explicitly and to cover all 18 production resources; the adapter-only format-contract fixture remains partial because it has no real rendered pages. A real alias bug found by this run was fixed: `format_report_path` and `format_audit_path` now both resolve to `format-report.json` instead of null/`verification.json`.

Limits: table/group/diagram preservation follows generic XML/relationship copying but has not received the same dedicated visual fixture coverage as native charts and pictures. Animations, SmartArt behavior and third-party embedded-object semantics still require native Office inspection. No official score is inferred from these local results.


## v3 quality gates + high-fidelity CJK validation (2026-12-22)

Scope: v3 adds enforced completion gates and fixes real defects found by higher-fidelity fixtures. All results below are local synthetic-interface tests, not official scores.

**Quality gates (work/v7-gated-test3, 5 assertion groups, all pass):**

1. `prepare_case.py` defaults to draft-only: no auto build, every page `needs_source_review=true`, payload includes `agent_next` + 900 s/700 s/180 s budget policy.
2. Uncurated draft build: independent verification `passed` but `status=partial`, `curation_status=awaiting_agent_curation`.
3. Curated but unreviewed build: `partial` with `pipeline_status=awaiting_agent_visual_review`.
4. Reviewing only 1 of N rendered pages: downgraded to `issues_found`, remains `partial`.
5. Full every-page hash-bound review + finalize: `passed/complete`, `contract_complete=true`.

**Regressions under the new gates (all pass):** `work/v7-chart-regression2` (native chart + workbook parts preserved, complete after gates) and `work/v7-template-regression2` (2 template sample slides cleared via flagged intermediate revisions, final official count 3, complete after gates). `harbor_case.py selftest` and module `py_compile` pass.

**High-fidelity CJK case (work/v8-cjk-paper):** 4-slide Chinese starting deck + real 11-layout OOXML target template + Chinese source PDF with figure. This fixture exposed and drove fixes for six real defects:

1. Chinese task misclassified as English (`Chinese cue` label bug) and `8 分钟` unparsed (generic minute pattern missing) — both fixed in `case_contract.py`.
2. Old-deck paragraphs were space-merged, causing merged/dropped bullets — extraction now preserves per-paragraph lines (`extract_old_slides`).
3. Title text reappeared as a bullet; cover claim duplicated as bullet; CJK claim-length threshold dropped authors — title/claim dedupe + CJK thresholds fixed.
4. Claims truncated at bare numeric fragments (e.g. `本文 120`) — `trim_excerpt` now uses CJK punctuation boundaries without requiring whitespace, never splits decimals, and drops trailing bare-number clauses.
5. Real template's zero-height inherited placeholders caused hard build rejection — recorded editable fallback geometry now applies to the actual placeholder; zero-size template-native date/footer/slide-number chrome is excluded from bounds checks (not edited content).
6. Title-vs-asset collision fix initially broke same-layout title consistency — avoidance height is now precomputed per layout and applied uniformly to every slide sharing it.

Final CJK run: verification `passed`; the Agent then **actually opened all 4 rendered PNGs** (cover title+authors, methods 3 bullets, results 2 bullets + source chart, conclusion 2 bullets; CJK glyphs intact, no clipping, chart aspect preserved, numbers 72.4%→85.1%, 6→2, n=120 match PDF page 1), recorded `agent_reviewed_pass` with all 4 reviewed files, and finalize reached `passed/complete` with 40 artifacts. Earlier uncurated/unreviewed stages of the same case correctly stayed `partial`.

**Path-type bug found by the gate test:** `materialize_reports` now coerces `case_path`/`task_path` to `Path` (a crashed finalize previously left a stale `result.json` looking complete).

Limits: v3 gate/regression drivers simulate curation by flag edits (they test the gate mechanism, not scientific review); only the v8 CJK case included actual Agent page inspection. The legacy 66/66 suite still predates v2/v3 and was not re-run as a full suite. Official `interface-example` resources are not publicly downloadable (verified via CLI/ARM/web); high-fidelity fixtures are the local substitute, not the hidden cases.


## v2 fast-workflow validation (2026-12-22)

These are later local synthetic interface checks, not official benchmark cases and not an official score. The legacy 66/66 suite below was executed on 2026-12-15 **before** the v2 changes and was **not** re-run as a full suite after them; only the targeted checks below plus module compilation and the adapter selftest were executed after v2 changes.

- `python -m py_compile` on `case_contract.py`, `prepare_case.py`, `build_pages.py`, `deck_assets.py`, `ooxml_deck.py`, `revise_deck.py`, `verify_revision.py`, `harbor_case.py`: passed.
- `python resources/harbor_case.py selftest`: passed (early partial skeleton, dynamic field binding, missing verification stays partial, case_id mismatch rejection).
- `work/v3-deck-test`: starting-deck content adaptation into an empty target template; 3/3 old slides mapped, real PDF evidence bound, independent verification passed, fresh PDF/PNG rendered, final `status=passed`, `contract_complete=true`.
- `work/v3-image-deck-test`: image-only old slide with figure attached to the target layout; embedded picture hash matched source, aspect check passed, final status passed.
- `work/v4-chart-test`: native chart graphicFrame plus `ppt/charts/chart1.xml` and embedded workbook copied; apply ledger and verification confirmed target/dependency parts; fresh LibreOffice PDF/PNG included the chart; final status passed. `chart-assets.json` recorded target part presence.
- `work/v5-merge-test`: 3-slide old deck adapted into official 2-slide count by merging old slides 2–3 onto final page; merged-source exclusion ledger present; PDF evidence and final status passed.
- `work/v6-template-slides-test`: target template with 2 example slides cleared through 2 explicit flagged intermediate `delete_slide` revisions, then 3 adapted pages added; template master/layout/theme protected bytes unchanged, final official count verified, final status passed.
- `work/v2-contract-test3`: broad dynamic `output_contract` field test; prior unresolved fields (`timing`, `geometry_consistency`, `batch_consistency`, `missing_information`, `uncertainty`, `run_log`, etc.) resolved via derived factual reports and metadata handling; final `contract_complete=true`. This is a synthetic contract-shape test, not proof every possible hidden contract key will auto-resolve.
- Boundaries: legacy full suite (including low-level geometry/negative tests) not re-run after v2; chart import covers standard DrawingML charts copied by relationship tree, not chart data rewriting; old-deck evidence matching relies on exact numeric tokens/page text and may mark pages `scientific=false` when PDF wording/number formatting differs.

## Final fresh execution (legacy baseline, 2026-12-15)

- Date: 2026-12-15 (Asia/Shanghai runtime).
- Scope: only `ppt-710fbc72/work/template-format-adapter`; fixtures are generated synthetic interface cases, not answers to any fixed benchmark case.
- Command:

  ```powershell
  python tests\run_full_suite.py --out work\inspection\format-run-04
  ```

- Output directory did not exist at the start of the final run. The runner refuses an existing output directory.
- Result: **passed, 66/66 tests** — 28 positive and 38 negative. No official score is claimed or inferred.

| Suite | Tests | Positive | Negative | Result |
|---|---:|---:|---:|---|
| Original real CLI/revision/render suite | 27 | 9 | 18 | passed |
| Helper/archive/prepare/evidence suite | 16 | 8 | 8 | passed |
| Format/font/theme/image suite | 12 | 7 | 5 | passed |
| New starting-deck/template adaptation suite | 5 | 2 | 3 | passed |
| Real shape-geometry suite | 6 | 2 | 4 | passed |
| **Total** | **66** | **28** | **38** | **passed** |

The six runner processes (`original-selftest`, `helper-selftest`, `format-selftest`, `adaptation-selftest`, `geometry-selftest`, and final `crosscheck-original-main`) all returned 0. See:

- `work/inspection/format-run-04/full-suite-report.json`
- `work/inspection/format-run-04/suite-execution.json`
- `work/inspection/format-run-04/test-report.json`
- `work/inspection/format-run-04/agent-tools/test-report.json`
- `work/inspection/format-run-04/format-tests/test-report.json`
- `work/inspection/format-run-04/adaptation-tests/test-report.json`
- `work/inspection/format-run-04/adaptation-tests/crosscheck-adapted-python-pptx.json`
- `work/inspection/format-run-04/geometry-tests/test-report.json`
- `work/inspection/format-run-04/geometry-tests/crosscheck-title-python-pptx.json`

## Actual runtime and independent opening

- Python 3.12.14; formal `resources/` execution passed AST stdlib/local-only inspection for **13** production files.
- LibreOffice **26.8.3.1**, actual fresh headless PDF export (`render-info.json` records executable, command, version and return code).
- System Poppler supplied actual PDF text, `pdffonts` and PNG rendering.
- `fc-list`/`fc-match` were discovered as system executables; no font package is bundled.
- `python-pptx 1.0.2` was used only in tests for fixture generation/style-tamper setup and read-only foreign opening. It opened the original final main deck, explicit-font deck, two-revision adapted deck and geometry-repaired title deck successfully; no crosscheck saves through python-pptx.
- Main crosscheck: 3 slides, 4 history entries, no CRC/duplicate/protected-part/history issue; current deck equals history tip.
- Explicit-font crosscheck: 3 slides, 1 history entry, no protected-part/history issue. Fresh PDF and PNG exist and the foreign crosscheck passed.
- Adapted-deck crosscheck: 3 slides, 2 history entries, current deck equals history tip, no CRC/duplicate/protected-part/history issue. It used the distinct target template as the original base.
- Geometry-title crosscheck: 3 slides, 1 history entry, current deck equals history tip, no CRC/duplicate/protected-part/history issue. Fresh title and figure PNGs were also opened and visually checked.

Evidence:

- `work/inspection/format-run-04/crosscheck-main-python-pptx.json`
- `work/inspection/format-run-04/format-tests/crosscheck-arial-python-pptx.json`
- `work/inspection/format-run-04/adaptation-tests/crosscheck-adapted-python-pptx.json`
- `work/inspection/format-run-04/format-tests/import-guard.json`
- `work/inspection/format-run-04/format-tests/cases/explicit-arial/render-info.json`
- `work/inspection/format-run-04/geometry-tests/title-batch/render-info.json`
- `work/inspection/format-run-04/geometry-tests/figure-positive/render-info.json`

A separate real empty-PATH probe also passed its expected-nonpass assertions: inspection was partial, revision committed nothing, and verification failed with source/render tool evidence. It is not included in the 66-test count. See `work/inspection/format-run-04/tool-failure/tool-failure-report.json`.

## New format tests and measured evidence

1. **Prepared positive + independent recomputation**: the normal prepared v002 deck passed fresh integrated verification with zero issues and `format_all_pass=true`. Standalone `format_audit.py` produced identical `required`/`measured`/`pass` check arrays. Reusing the independent output path returned 2 and left its SHA-256 unchanged.
2. **Null font inheritance**: `font_family=null` preserved the starting deck's explicit `Arial` run and caused no `font_family_drift`; no implicit Arial policy was created.
3. **Explicit available Arial**: the edited target run contains real `a:latin typeface="Arial"` and `a:ea typeface="Arial"`. Exact system matching found `C:/WINDOWS/Fonts/arial.ttf`. Fresh PDF raw font names were `BAAAAA+Arial-BoldMT`, `CAAAAA+ArialMT`, and `DAAAAA+ArialMT`; subset/style normalization matched Arial while raw names remained in the report. Integrated status passed.
4. **Expected missing-font nonpass**: OOXML genuinely requested `Definitely Missing Font 710FBC72`. Exact discovery found no such family. `fc-match` reported fallback `DejaVu Sans` (`C:/WINDOWS/Fonts/DejaVuSans.ttf`), explicitly marked non-satisfying. Actual PDF fonts were Arial variants plus `EAAAAA+ArialUnicodeMS`, not the requested family. `font_system_unavailable` and `font_rendered_missing_or_substituted` entered total verification; status failed. Other pre-existing explicit Arial runs also correctly raised explicit-policy drift; these extra issues did not hide the format failure.
5. **Expected image-aspect nonpass**: the real evidence-bound figure was copied from the existing v002 image output. Positive native PNG dimensions were 2084×1209, source aspect 1.7237386269644335, display aspect 1.7237386104176002, relative error 9.599386460387933e-09 (passes 0.002). Increasing only display width from 6,462,365 to 7,754,838 EMU produced display aspect 2.0684863325011205 and relative error 0.19999998848073636; `image_aspect_ratio` failed. It was the only format-report issue in that negative case.
6. **Expected title-geometry nonpass**: one inherited title changed from `[457200,274638,8229600,1143000]` to `[457200,366078,8229600,1143000]`; x/width/height stayed intact. The shared layout then had two measured title bboxes and `same_layout_title_geometry` failed. All title/body positions remain recorded.
7. **Expected template-signature nonpass**: a comment-only byte change to `ppt/slideMasters/slideMaster1.xml` changed its SHA-256 and failed against `versions/v001.spec.json:first_base`.
8. **Measured theme contrast positive**: both real `theme1.xml` and `theme2.xml` define `dk1` as `sysClr windowText`, `lastClr=000000`, and `lt1` as `sysClr window`, `lastClr=FFFFFF`. Computed luminances were 0 and 1; WCAG contrast was **21.0** for each, passing the default 4.5 requirement.
9. **Expected contrast negative**: exactly the same measured 21.0 ratios failed the deliberately impossible threshold 21.0001.
10. **Dynamic Harbor aliases**: `format_report`, `format_audit`, `format_audit_path`, and `format_report_path` all resolved to `format-report.json` through the real finalizer.
11. **AST/import poison**: all 13 production resources passed; all five standalone format-audit invocations ran with `pptx`, `pymupdf`, `PIL`, and `numpy` poisoned.
12. **Foreign reader/fresh output**: the explicit-font PPTX passed read-only python-pptx opening and retained fresh LibreOffice PDF/PNG evidence.

All negative cases used disposable copies. Positive source decks and the verified v002 control were not modified. Hash/history anomalies in full verification never substitute for the named format issue.

## Adaptation tests and measured evidence

The five new counted tests use copies of the existing three-page synthetic starting deck/PDF and a real empty target derived from the existing synthetic template with a distinct master comment and theme accent. They are synthetic software cases, not a future benchmark answer. All formal prepare/revise/verify/format/archive CLIs ran with third-party imports poisoned.

1. **Full target-template migration positive**: three complete `page_map` entries and three real add-only operations produced three slides from the empty target. The prepared base was the target, not the old starting deck. Actual source starting-deck SHA-256 was `6aeb92ea3aedf2affc30ca973635ff31f169065d9005c0086c0fd35ca37ef28a`; target template SHA-256 was `5f81811b09ee956e07766ecfb8a6be52b9a1a314fa1f9191f763506958a35dbd`. All 13 target master/layout/theme XML parts matched the output, their package bytes were also compared directly, and the protected set differed from the old starting deck. Source/target/PDF hashes stayed unchanged. `revision.json`, `result.json`, frozen spec and mapping sidecar contain the actual adaptation and resolution evidence. Fresh LibreOffice/Poppler verification and an independent format audit both passed. `archive_sources` retained byte-identical starting and template copies.

   **Automatic source hash filling (within test 1)**: omitted per-page hashes were measured as `6ef243f783ded6d54219ceb89017a21a96cbd0bb0b3bba0c3b3b6bd954208724`, `18013348bc7d0059e17cc6b614805418413ee69d92bab9cff6d9d9340182262e`, and `33f034cfc3a0b9c834be6ba7a1bfe5972cc6c70a54df4aa9a6e68565b0178715` for source pages 1–3. The coverage manifest lists every real source slide exactly once and target indices 1–3 uniquely. These values identify normalized source visible text only; no post-rewrite text equality is claimed.

2. **Omitted-adaptation inheritance positive**: the second local plan had no `adaptation` key. Prepare inherited the exact v001 canonical value, recorded `inherited_from_current_validated_revision`, revise preserved it in v002 spec/revision/result, fresh verification passed, and a standalone audit independently recomputed real source/target hashes, source coverage, source text hashes and the immutable v001 target-base identity. The read-only python-pptx crosscheck passed with 3 slides, 2 history entries and no integrity/protected-part issues.
3. **Coverage negatives (one counted test)**: deleting source page 2 from the ledger rejected with `missing real source slides [2]`; mapping page 2 and also excluding it rejected with `occurs more than once`. Both returned prepare exit 2 and created neither formal spec nor mapping sidecar. The already verified positive output remained passed and unchanged.
4. **Target/base identity and reprovided-consistency negative**: pairing `base_deck={"role":"starting_deck"}` with a different target was rejected independently by prepare and direct revise before any deck/history output. An identical reprovided v003 plan was accepted by prepare, while changing a page-ledger reason was rejected by both prepare and direct revise; the watched current deck/history/revision/spec/result hashes stayed unchanged.
5. **Wrong source-text hash and malformed-audit negative**: supplying 64 zeroes as page 1 `source_text_sha256` failed prepare and direct revise against the real measured hash above, with no deck/history output. A malformed source selector in a disposable spec also produced a completed failed independent format report containing `adaptation_source_hash`, `adaptation_ledger_recomputation` and `adaptation_metadata_mismatch`, not an auditor crash. Correct prepare-filled hashes are covered by tests 1–2.

The adaptation report is `work/inspection/format-run-04/adaptation-tests/test-report.json`; independent v001/v002 audit reports and the archive manifest are in the same directory. Existing no-adaptation cases additionally exercised the new audit's `not_requested/pass` path, so the old 55 tests still pass without a new requirement.

Boundaries: source coverage is mandatory but target coverage may be partial when explicit operations author unmapped targets. Adaptation is fixed at lineage v001; later current-deck bases do not replace the immutable target-base identity. Role ambiguity, exact inventory membership and current file hashes remain hard preconditions. Page maps and text hashes do not certify scientific content, narrative equivalence, aesthetics or an official score; original PDF evidence checks remain necessary.

## Geometry tests and measured evidence

The six new counted tests use real disposable copies of the generated three-page starting deck and the verified evidence-figure v002 control. Every formal prepare/revise/verify/audit CLI ran with third-party imports poisoned. The new operations are recorded in result/revision/diff metadata, and the title batch's `geometry_shapes` contains only its two explicit targets.

1. **Same-layout title batch positive**: slides 2 and 3 started with title-y offsets of 91,440 and 182,880 EMU. One prepared two-operation revision restored both to the actual layout title bbox `[457200,274638,8229600,1143000]`. Every non-target shape record and all protected master/layout/theme/notes-master bytes remained unchanged; all visible text remained identical. Fresh LibreOffice/Poppler verification and independent `format_audit` passed. Read-only python-pptx crosscheck passed with three slides and one history entry. Final deck SHA-256 was `afa245099a512f8128f62823a91f3ccec3d208e5919f696146d0a3a8279cee9a`; its fresh slide-2 PNG was opened.
2. **Evidence figure proportional geometry positive**: the real bound figure changed from `[1340817,2743200,6462365,3749040]` to `[1005840,2788920,6583680,3819419]` EMU. Native/srcRect source aspect was `1.7237386269644335`, realized display aspect `1.7237386105059433`, relative error `9.548135586721398e-09` (limit `0.002`). Page-gold `display_bbox_emu` equals the realized rect, embedded image hash stayed unchanged, and fresh integrated plus independent format verification passed. The fresh figure-page PNG was opened.
3. **Evidence figure stretch negative**: a 20% width-only stretch produced prospective relative error `0.19999998854223736`. Revise returned 2 with the aspect error before commit; hashes of every file in the delivery tree remained identical and no v004 snapshot appeared.
4. **Bounds/collision negative**: a 10-inch-wide title at left 0.5 inch exceeded the real 10-inch slide and was rejected. Moving that title onto the occupied body rectangle was independently rejected as `overlaps occupied non-target shape`; the delivery tree stayed byte-identical after both attempts.
5. **Wrong target/mixed-hash negative**: 64 zeroes failed the real shape precondition. The same body shape in `replace_text` plus `set_shape_geometry` was rejected by prepare (no spec/mapping) and by direct revise (no commit), with no post-edit hash simulation.
6. **Independent scope negative**: changing a geometry target run's bold style in a disposable delivered deck caused fresh verification to fail with `geometry_non_bbox_drift`, `geometry_non_bbox_xml`, `current_slide_diff`, `current_not_tip` and `gold_core`. Geometry permission therefore did not waive style or integrity checks.

The collision implementation ignores no more than 1270 EMU (0.1 pt) on either axis, solely for rounding-level edge contact; actual occupied area remains forbidden. Only page-gold evidence-bound pictures are subject to mandatory geometry aspect validation, leaving unbound decorative pictures without an invented scientific-figure requirement. Full evidence is under `work/inspection/format-run-04/geometry-tests/`, including CLI logs, fresh render reports, independent format reports and the foreign crosscheck.

## Completion boundaries

No unexpected final-suite failure remains. These tests establish software behavior on the local host and real generated PPTX/PDF/PNG files; they do not establish scientific quality, aesthetics, an official score, or results on the three future Agent-authored cases.
