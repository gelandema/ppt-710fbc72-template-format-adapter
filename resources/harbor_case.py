#!/usr/bin/env python3
"""Local Harbor adapter: dynamic output_contract mirroring, early partials, review records.

Commands:
  inspect  - inspect case/task and list dynamic contract fields
  init     - write an honest partial result.json immediately from the real case
  review   - record a factual automated render review (or an Agent-reviewed record)
  finalize - bind all generated artifacts and dynamic contract fields, keeping honest status
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import tempfile
from datetime import datetime, timezone
from pathlib import Path

from case_contract import (
    array_item_type, contract_spec, expected_type, discover_official,
)

EXTENSIONS = (".pptx", ".pdf", ".png", ".json", ".jsonl", ".md", ".txt", ".csv", ".log")
SPECIAL_METADATA = {"missing_information", "uncertainty"}


def load_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def now():
    return datetime.now(timezone.utc).isoformat()


def dump_result(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    text = json.dumps(value, ensure_ascii=False, indent=2) + "\n"
    fd, tmp = tempfile.mkstemp(prefix=path.name + ".", dir=str(path.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            handle.write(text)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def contract_fields(contract):
    return contract_spec({"output_contract": contract})[0]


def inventory(root, exclude=None):
    root = Path(root)
    excluded = []
    for item in exclude or []:
        try:
            excluded.append(Path(item).resolve())
        except OSError:
            pass
    records = []
    if not root.is_dir():
        return records
    for path in sorted(p for p in root.rglob("*") if p.is_file() and not p.is_symlink()):
        try:
            resolved = path.resolve()
            if any(resolved == item or item in resolved.parents for item in excluded):
                continue
            raw = path.read_bytes()
        except OSError:
            continue
        records.append({"path": str(path), "relative_path": path.relative_to(root).as_posix(),
                        "bytes": len(raw), "sha256": hashlib.sha256(raw).hexdigest()})
    return records


def _rel(output_dir, path):
    path = Path(path)
    if not path.is_file():
        return None
    try:
        return path.resolve().relative_to(Path(output_dir).resolve()).as_posix()
    except ValueError:
        return str(path.resolve())


def _read_if(path, default=None):
    path = Path(path)
    if not path.is_file():
        return default
    try:
        return load_json(path)
    except Exception:
        return default


def _file_record(output_dir, path):
    rel = _rel(output_dir, path)
    if rel is None:
        return None
    return {"path": rel, "sha256": sha256(path), "bytes": Path(path).stat().st_size}


def _contract_values_file(case_path, output_dir, explicit=None):
    candidates = []
    if explicit:
        candidates.append(Path(explicit))
    candidates += [Path(case_path).resolve().parent / "contract_values.json",
                   Path("/app/work/contract_values.json"),
                   Path(output_dir).resolve().parent / "work" / "contract_values.json"]
    for path in candidates:
        if path.is_file():
            data = _read_if(path)
            if isinstance(data, dict):
                values = data.get("values") if isinstance(data.get("values"), dict) else data
                return values, str(path)
    return {}, None


def _deck_summary(output_dir):
    deck = Path(output_dir) / "presentation.pptx"
    summary = {"path": "presentation.pptx" if deck.is_file() else None,
               "exists": deck.is_file(), "slide_count": None, "slides": []}
    if not deck.is_file():
        return summary
    try:
        from ooxml_deck import open_presentation
        from revision_core import deck_semantics
        sem = deck_semantics(open_presentation(deck))
        summary.update({"slide_count": len(sem.get("slides", [])),
                        "slide_width_emu": sem.get("slide_width"), "slide_height_emu": sem.get("slide_height"),
                        "slides": [{"slide_id": s.get("slide_id"), "slide_index": s.get("slide_index"),
                                    "layout": s.get("layout"), "title": next((sh.get("text", "") for sh in s.get("shapes", [])
                                                                              if "TITLE" in str(sh.get("placeholder", {}).get("type", ""))), ""),
                                    "text_shape_count": sum(1 for sh in s.get("shapes", []) if sh.get("text")),
                                    "picture_count": sum(1 for sh in s.get("shapes", []) if sh.get("image_sha256")),
                                    "notes": s.get("notes", "")} for s in sem.get("slides", [])]})
    except Exception as exc:
        summary["error"] = str(exc)
    return summary


def _page_gold(output_dir):
    data = _read_if(Path(output_dir) / "page-gold.json", {})
    return data if isinstance(data, dict) else {}


def _history(output_dir):
    data = _read_if(Path(output_dir) / "history.json", {})
    return data if isinstance(data, dict) else {}


def _verification_summary(output_dir):
    verification = _read_if(Path(output_dir) / "verification.json", {})
    if not isinstance(verification, dict):
        verification = {}
    format_report = _read_if(Path(output_dir) / "format-report.json", {})
    visual = _read_if(Path(output_dir) / "visual-review.json", _read_if(Path(output_dir) / "visual_review.json", {})) or {}
    checks = []
    if verification:
        checks.append({"name": "independent_revision_verification",
                       "status": verification.get("status"),
                       "path": "verification.json" if (Path(output_dir) / "verification.json").is_file() else None,
                       "issue_count": verification.get("issue_count"),
                       "issues": verification.get("issues", [])[:20]})
    if isinstance(format_report, dict) and format_report:
        checks.append({"name": "template_format_audit",
                       "status": "passed" if format_report.get("all_pass") is True else "issues",
                       "path": "format-report.json",
                       "issue_count": len(format_report.get("issues", []) or []),
                       "issues": (format_report.get("issues") or [])[:20]})
    if isinstance(visual, dict) and visual:
        checks.append({"name": "render_visual_review",
                       "status": visual.get("status"),
                       "path": "visual-review.json" if (Path(output_dir) / "visual-review.json").is_file() else "visual_review.json",
                       "reviewer": visual.get("reviewer"),
                       "manual_visual_inspection": visual.get("manual_visual_inspection")})
    return verification, format_report if isinstance(format_report, dict) else {}, visual, checks


def _speaker_notes_text(output_dir):
    gold = _page_gold(output_dir)
    lines = ["# Speaker notes", ""]
    if gold.get("pages"):
        for index, page in enumerate(gold.get("pages", []), 1):
            lines.append("## Slide %d: %s" % (index, page.get("title") or ""))
            lines.append("")
            lines.append(page.get("notes") or "_No speaker notes recorded._")
            lines.append("")
    else:
        deck = _deck_summary(output_dir)
        for index, slide in enumerate(deck.get("slides", []), 1):
            lines.append("## Slide %d: %s" % (index, slide.get("title") or ""))
            lines.append("")
            lines.append(slide.get("notes") or "_No speaker notes recorded._")
            lines.append("")
    if len(lines) == 2:
        lines.append("_No slide notes are available in the current output._")
    return "\n".join(lines).rstrip() + "\n"


def _outline(output_dir, case):
    deck = _deck_summary(output_dir)
    gold = _page_gold(output_dir)
    gold_by_id = {page.get("slide_id"): page for page in gold.get("pages", []) if isinstance(page, dict)}
    slides = []
    for index, slide in enumerate(deck.get("slides", []), 1):
        page = gold_by_id.get(slide.get("slide_id"), {})
        slides.append({"index": index, "slide_id": slide.get("slide_id"), "layout": slide.get("layout"),
                       "title": page.get("title") or slide.get("title") or "",
                       "claim": page.get("claim"), "notes": page.get("notes") or slide.get("notes", ""),
                       "speaker_notes": page.get("notes") or slide.get("notes", ""),
                       "evidence_count": len(page.get("shape_evidence", []) or []) + len(page.get("figure_evidence", []) or []),
                       "picture_count": slide.get("picture_count")})
    return {"schema": "deck-outline/1", "case_id": str(case.get("case_id", case.get("id", ""))),
            "slide_count": deck.get("slide_count"),
            "slide_size": {"width_emu": deck.get("slide_width_emu"), "height_emu": deck.get("slide_height_emu")},
            "slides": slides}


def _page_report(output_dir, case):
    deck = _deck_summary(output_dir)
    gold = _page_gold(output_dir)
    gold_pages = gold.get("pages", []) if isinstance(gold.get("pages"), list) else []
    pages = []
    for index, slide in enumerate(deck.get("slides", []), 1):
        page = gold_pages[index - 1] if index - 1 < len(gold_pages) and isinstance(gold_pages[index - 1], dict) else {}
        pages.append({"index": index, "slide_id": slide.get("slide_id"), "layout": slide.get("layout"),
                      "title": page.get("title") or slide.get("title") or "",
                      "claim": page.get("claim"),
                      "text_shape_count": slide.get("text_shape_count"),
                      "picture_count": slide.get("picture_count"),
                      "speaker_notes_present": bool((page.get("notes") or slide.get("notes") or "").strip()),
                      "shape_evidence": page.get("shape_evidence", []),
                      "figure_evidence": page.get("figure_evidence", []),
                      "picture_assets": page.get("picture_assets", []),
                      "fallback_placeholders": page.get("fallback_placeholders", [])})
    return {"schema": "page-report/1", "case_id": str(case.get("case_id", case.get("id", ""))),
            "slide_count": deck.get("slide_count"), "pages": pages,
            "note": "Generated from the actual editable OOXML output and its bound evidence map."}


def _change_log(output_dir):
    history = _history(output_dir)
    entries = []
    for entry in history.get("entries", []) or []:
        item = {"revision": entry.get("id"), "parent": entry.get("parent"), "reason": entry.get("reason"),
                "created_utc": entry.get("created_utc"), "snapshot_sha256": entry.get("snapshot_sha256")}
        revision_path = Path(output_dir) / str(entry.get("revision", ""))
        revision = _read_if(revision_path, {})
        ops = []
        for applied in (revision.get("changes", {}).get("applied_operations", []) if isinstance(revision, dict) else []):
            if not isinstance(applied, dict):
                continue
            ops.append({key: applied.get(key) for key in ("operation_index", "op", "slide_id", "shape_id",
                                                          "shape_name", "title_shape_id", "body_shape_id",
                                                          "before_text", "after_text", "asset_sha256")
                        if key in applied})
        item["applied_operations"] = ops
        entries.append(item)
    return {"schema": "change-log/1", "revisions": entries,
            "revision_count": len(entries),
            "note": "Chronological immutable revision lineage from history.json."}


def _write_derived_reports(output_dir, case, task_text):
    """Create factual contract-support reports from actual outputs (never fake checks)."""
    output_dir = Path(output_dir)
    deck = _deck_summary(output_dir)
    if not deck.get("exists"):
        return
    gold = _page_gold(output_dir)
    history = _history(output_dir)
    verification, format_report, visual, checks = _verification_summary(output_dir)
    render = _read_if(output_dir / "render-result.json", {}) or {}
    outline = _read_if(output_dir / "outline.json", _outline(output_dir, case)) or {}
    official, official_sources, _ = discover_official(case, task_text)
    slide_count = deck.get("slide_count") or 0
    total_minutes = official.get("time_minutes") or 0
    seconds_per_slide = round(float(total_minutes) * 60.0 / slide_count, 2) if slide_count else None
    timing = {"schema": "timing-plan/1", "case_id": str(case.get("case_id", case.get("id", ""))),
              "total_minutes": total_minutes, "total_seconds": round(float(total_minutes) * 60.0, 2),
              "slide_count": slide_count, "seconds_per_slide": seconds_per_slide,
              "slides": [{"index": index, "slide_id": slide.get("slide_id"), "title": slide.get("title", ""),
                          "allocated_seconds": seconds_per_slide}
                         for index, slide in enumerate(outline.get("slides", []), 1)],
              "basis": "Even allocation of the official duration; a planning estimate, not measured speaking time.",
              "official_sources": official_sources}
    (output_dir / "timing.json").write_text(json.dumps(timing, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    pages = gold.get("pages", [])
    claims = {"schema": "claim-evidence/1", "case_id": str(case.get("case_id", case.get("id", ""))),
              "source_pdf": gold.get("source_pdf"), "source_pdf_sha256": gold.get("source_pdf_sha256"),
              "claims": [{"slide_id": page.get("slide_id"), "slide_index": page.get("slide_index"),
                          "title": page.get("title", ""), "claim": page.get("claim", ""),
                          "shape_evidence_count": len(page.get("shape_evidence", []) or []),
                          "figure_evidence_count": len(page.get("figure_evidence", []) or []),
                          "notes_evidence_present": page.get("notes_evidence") is not None,
                          "shape_evidence": [{"shape_id": item.get("shape_id"), "shape_name": item.get("shape_name"),
                                              "scientific": item.get("scientific"),
                                              "evidence_pages": [ev.get("page") for ev in item.get("evidence", [])]}
                                             for item in page.get("shape_evidence", []) or []]}
                         for page in pages],
              "note": "Claims and evidence bindings are extracted from page-gold.json; semantic sufficiency is not independently certified."}
    (output_dir / "claim-evidence.json").write_text(json.dumps(claims, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    shape_bindings = sum(len(page.get("shape_evidence", []) or []) for page in pages)
    figure_bindings = sum(len(page.get("figure_evidence", []) or []) + len(page.get("picture_assets", []) or [])
                          for page in pages)
    citation = {"schema": "citation-audit/1", "source_pdf_sha256": gold.get("source_pdf_sha256"),
                "page_count": slide_count, "shape_evidence_bindings": shape_bindings,
                "figure_or_picture_bindings": figure_bindings,
                "notes_evidence_pages": sum(1 for page in pages if page.get("notes_evidence") is not None),
                "validation_status": verification.get("status", "missing"),
                "all_evidence_checks_passed": verification.get("status") == "passed",
                "note": "Exact-quote and numeric-token checks are technical; they do not certify semantic completeness."}
    (output_dir / "citation-audit.json").write_text(json.dumps(citation, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    fmt_checks = format_report.get("checks", []) if isinstance(format_report, dict) else []
    def check_pass(check_id):
        for item in fmt_checks:
            if item.get("id") == check_id:
                return item.get("pass")
        return None
    geometry = {"schema": "geometry-report/1", "slide_count": slide_count,
                "format_check_status": "passed" if format_report.get("all_pass") else "unchecked_or_failed",
                "checks": [{"id": item.get("id"), "pass": item.get("pass")}
                           for item in fmt_checks if item.get("id") in {"template_signature", "layout_membership",
                                                                        "slide_constraints", "same_layout_title_geometry",
                                                                        "image_aspect_ratio", "render_evidence"}],
                "all_pass": verification.get("status") == "passed" and format_report.get("all_pass") is True,
                "batch_consistency": verification.get("status") == "passed",
                "note": "Derived from the independent format/verification reports; no separate visual geometry claim is invented."}
    (output_dir / "geometry-report.json").write_text(json.dumps(geometry, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    charts = []
    package_parts = set()
    try:
        from ooxml_deck import open_presentation
        package_parts = set(open_presentation(output_dir / "presentation.pptx").package.parts)
    except Exception:
        package_parts = set()
    for page in pages:
        for item in page.get("chart_assets", []) or []:
            chart = {"slide_id": page.get("slide_id"), "slide_index": page.get("slide_index"),
                     "shape_id": item.get("shape_id"), "shape_name": item.get("shape_name"),
                     "source_chart_part": item.get("source_chart_part"),
                     "target_chart_part": item.get("target_chart_part"),
                     "copied_parts": item.get("copied_parts"), "display_bbox_emu": item.get("display_bbox_emu"),
                     "source_bbox_emu": item.get("source_bbox_emu")}
            chart["target_parts_present"] = bool(item.get("target_chart_part") in package_parts and
                                                  all(part in package_parts for part in item.get("copied_parts", []) or []))
            charts.append(chart)
    chart_report = {"schema": "chart-assets/1", "chart_count": len(charts), "charts": charts,
                    "verification_status": verification.get("status"),
                    "all_native_charts_preserved": verification.get("status") == "passed" and
                                                   all(item.get("target_parts_present") for item in charts),
                    "note": "Native chart graphicFrames and copied chart/embedded-workbook parts are audited from page-gold.json and the final package; zero charts is reported as zero, not as invented preservation."}
    (output_dir / "chart-assets.json").write_text(json.dumps(chart_report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    preservation = {"schema": "preservation/1",
                    "template_signature_preserved": check_pass("template_signature"),
                    "layout_membership_preserved": check_pass("layout_membership"),
                    "surgical_scope_preserved": verification.get("status") == "passed",
                    "all_template_structures_preserved": bool(check_pass("template_signature") and check_pass("layout_membership")),
                    "adaptation": format_report.get("adaptation") if isinstance(format_report, dict) else None,
                    "note": "Template/layout/master/theme preservation is read from the independent format audit."}
    (output_dir / "preservation.json").write_text(json.dumps(preservation, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    revisions = []
    for entry in history.get("entries", []) or []:
        revisions.append({"id": entry.get("id"), "parent": entry.get("parent"), "created_utc": entry.get("created_utc"),
                          "reason": entry.get("reason"), "snapshot_sha256": entry.get("snapshot_sha256")})
    run_log = {"schema": "run-log/1", "case_id": str(case.get("case_id", case.get("id", ""))),
               "revisions": revisions,
               "verification": {"status": verification.get("status"), "issue_count": verification.get("issue_count")},
               "render": {"mode": render.get("mode"), "status": render.get("status"),
                          "pdf": render.get("pdf"), "pdf_sha256": render.get("pdf_sha256"),
                          "page_count": len(render.get("pages", []) or [])},
               "visual_review": {"status": visual.get("status"), "reviewer": visual.get("reviewer"),
                                 "manual_visual_inspection": visual.get("manual_visual_inspection")},
               "note": "Derived from immutable history/render/verification files; no synthetic runtime metrics."}
    (output_dir / "run-log.json").write_text(json.dumps(run_log, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    comparison = {"schema": "comparison/1", "slide_diff": "slide-diff.json", "history": "history.json",
                  "revision_count": len(revisions), "revisions": revisions,
                  "applied_operations": sum(len(item.get("applied_operations", []) or [])
                                            for item in _change_log(output_dir).get("revisions", [])),
                  "note": "Before/after page records are in slide-diff.json; lineage is in history.json."}
    (output_dir / "comparison.json").write_text(json.dumps(comparison, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    result_path = output_dir / "result.json"
    existing_result = _read_if(result_path, {}) or {}
    provenance_inputs = (existing_result.get("input_provenance") or {}).get("inputs", [])
    source_index = {"schema": "source-index/1", "case_id": str(case.get("case_id", case.get("id", ""))),
                    "source_pdf": gold.get("source_pdf"), "source_pdf_sha256": gold.get("source_pdf_sha256"),
                    "input_files": provenance_inputs,
                    "evidence_map": "evidence-map.json",
                    "note": "Inputs are the real platform inventory; no internet source is claimed."}
    (output_dir / "source-index.json").write_text(json.dumps(source_index, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def materialize_reports(case_path, task_path, output_dir, make_visual=True):
    output_dir = Path(output_dir)
    case_path = Path(case_path)
    task_path = Path(task_path)
    case = load_json(case_path)
    output_dir.mkdir(parents=True, exist_ok=True)
    outline = _outline(output_dir, case)
    if (output_dir / "presentation.pptx").is_file():
        (output_dir / "outline.json").write_text(json.dumps(outline, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        (output_dir / "page-report.json").write_text(json.dumps(_page_report(output_dir, case), ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        notes_text = _speaker_notes_text(output_dir)
        # Regenerate only from actual current gold/deck so notes never go stale.
        (output_dir / "speaker-notes.md").write_text(notes_text, encoding="utf-8")
        (output_dir / "change-log.json").write_text(json.dumps(_change_log(output_dir), ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        _write_derived_reports(output_dir, case, task_path.read_text(encoding="utf-8-sig"))
    if make_visual and (output_dir / "presentation.pptx").is_file() and (output_dir / "rendered" / "presentation.pdf").is_file():
        if not (output_dir / "visual-review.json").is_file() and not (output_dir / "visual_review.json").is_file():
            auto_review(case_path, task_path, output_dir)
    elif make_visual and (output_dir / "presentation.pptx").is_file():
        # Keep an explicit not-reviewed record instead of silently implying visual success.
        record = {"schema": "visual-review/1", "deck_sha256": sha256(output_dir / "presentation.pptx"),
                  "status": "not_performed", "manual_visual_inspection": False,
                  "reviewer": "pipeline_missing_render", "issues": ["Rendered PDF/PNG previews are missing."],
                  "reviewed_files": [], "reviewed_utc": now(),
                  "limitations": ["No visual claim is made without an actual rendered PDF/PNG."]}
        (output_dir / "visual-review.json").write_text(json.dumps(record, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def _sample_png_metrics(path, step=32):
    """Fast sampled audit; never claims exact pixel counts. Stdlib only."""
    try:
        from png_tools import read_png, rgb_pixels
        image = read_png(path)
        rgb = rgb_pixels(image)
        width, height = image["width"], image["height"]
        pixels = width * height
        nonwhite = dark = 0
        sampled = 0
        stride = max(1, int(step))
        for index in range(0, pixels, stride):
            offset = index * 3
            r, g, b = rgb[offset], rgb[offset + 1], rgb[offset + 2]
            sampled += 1
            if (r, g, b) != (255, 255, 255):
                nonwhite += 1
                if min(r, g, b) < 245:
                    dark += 1
        return {"width": width, "height": height, "mode": image.get("mode"),
                "sample_step_pixels": stride, "sampled_pixels": sampled,
                "sampled_nonwhite": nonwhite, "sampled_dark": dark,
                "sampled_nonwhite_fraction": round(nonwhite / sampled, 6) if sampled else 0.0,
                "sampled_dark_fraction": round(dark / sampled, 6) if sampled else 0.0,
                "blank_by_sample": nonwhite == 0, "degenerate_by_sample": dark == 0}
    except Exception as exc:
        return {"error": str(exc)}


def auto_review(case_path, task_path, output_dir, reviewer="deterministic_render_audit"):
    """Write a factual structured review of actual rendered pages; no aesthetic claim."""
    output_dir = Path(output_dir)
    deck = output_dir / "presentation.pptx"
    pdf = output_dir / "rendered" / "presentation.pdf"
    if not deck.is_file() or not pdf.is_file():
        raise ValueError("Auto review requires actual presentation.pptx and rendered/presentation.pdf.")
    pngs = sorted(path for path in (output_dir / "rendered").glob("*.png")
                  if re.search(r"(?:^|[-_])(\d+)(?:\.png$)", path.name))
    deck_summary = _deck_summary(output_dir)
    render = _read_if(output_dir / "render-result.json", {}) or {}
    issues, checks = [], []
    files = []
    for png in pngs:
        metrics = _sample_png_metrics(png)
        files.append({"path": _rel(output_dir, png), "sha256": sha256(png), **metrics})
        if "error" in metrics:
            issues.append("Rendered page could not be audited: %s (%s)" % (png.name, metrics["error"]))
        elif metrics.get("degenerate_by_sample"):
            issues.append("Rendered page appears fully blank/degenerate by sampled pixels: %s" % png.name)
    expected = deck_summary.get("slide_count")
    checks.append({"id": "rendered_page_count_matches_slides",
                   "pass": expected is not None and len(pngs) == expected,
                   "measured": {"png_count": len(pngs), "slide_count": expected}})
    checks.append({"id": "all_rendered_pages_nonblank_by_sample",
                   "pass": not any("blank/degenerate" in item or "could not be audited" in item for item in issues),
                   "measured": {"audited_pages": len(pngs)}})
    checks.append({"id": "render_report_deck_pdf_hashes_match_actual",
                   "pass": render.get("deck_sha256") == sha256(deck) and render.get("pdf_sha256") == sha256(pdf),
                   "measured": {"render_report_present": bool(render)}})
    checks.append({"id": "verification_has_no_failed_issues",
                   "pass": (_read_if(output_dir / "verification.json", {}) or {}).get("status") == "passed",
                   "measured": {"verification_status": (_read_if(output_dir / "verification.json", {}) or {}).get("status")}})
    for check in checks:
        if not check["pass"]:
            issues.append("Review check failed: %s" % check["id"])
    status = "technical_pass" if not issues and len(pngs) == expected else "issues_found"
    record = {"schema": "visual-review/1", "case_id": str(load_json(case_path).get("case_id", load_json(case_path).get("id", ""))),
              "deck_sha256": sha256(deck), "pdf_sha256": sha256(pdf),
              "reviewed_utc": now(), "reviewer": reviewer, "manual_visual_inspection": False,
              "all_pages_opened": False,
              "status": status,
              "checks": checks, "issues": issues,
              "reviewed_files": files,
              "render_report": _file_record(output_dir, output_dir / "render-result.json"),
              "limitations": [
                  "Automated checks cover actual render existence, page count, sampled blank/degenerate pixels and hash consistency.",
                  "They do not certify narrative quality, typography aesthetics, overlap after rasterization or font-family taste; an Agent should open representative PNGs when visual quality matters.",
                  "Manual visual inspection was not claimed by reviewer %s." % reviewer,
              ]}
    (output_dir / "visual-review.json").write_text(json.dumps(record, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    # Do not keep a stale alternate copy.
    alternate = output_dir / "visual_review.json"
    if alternate.is_file():
        alternate.unlink()
    return record


def init_result(case_path, task_path, output_dir, force=False):
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    case = load_json(case_path)
    case_id = str(case.get("case_id", case.get("id", "")))
    if not case_id:
        raise ValueError("case.json requires case_id or id")
    result_path = output_dir / "result.json"
    if result_path.is_file() and not force:
        existing = load_json(result_path)
        if existing.get("case_id") is not None and str(existing.get("case_id")) != case_id:
            raise ValueError("case_id mismatch between existing result.json and case.json")
        result = existing
    else:
        result = {}
    fields, required, schemas, _ = contract_spec(case)
    task_text = Path(task_path).read_text(encoding="utf-8-sig")
    official, official_sources, uncertainties = discover_official(case, task_text)
    result.setdefault("schema", "academic-ppt-result/2")
    result["case_id"] = case_id
    result.setdefault("status", "partial")
    result.setdefault("case_status", "incomplete")
    result.setdefault("pipeline_status", "initialized early partial result before slide workflow completion")
    result.setdefault("parse", {"status": "ok", "source": "stdlib json", "warnings": []})
    if not result.get("parse") or not isinstance(result.get("parse"), dict):
        result["parse"] = {"status": "ok", "source": "stdlib json", "warnings": []}
    result.setdefault("created_utc", now())
    result["updated_utc"] = now()
    result.setdefault("artifact", None)
    result.setdefault("artifacts", [])
    result.setdefault("evidence", [])
    result.setdefault("verification", [])
    result.setdefault("verification_status", "missing")
    result.setdefault("change_log", [])
    missing = result.get("missing_information")
    if not isinstance(missing, list):
        missing = []
    for item in uncertainties:
        if item not in missing:
            missing.append(item)
    if not any(isinstance(item, dict) and item.get("field") == "official.target_slide_count" for item in missing):
        if official.get("target_slide_count") is None:
            item = {"category": "cannot_judge", "field": "official.target_slide_count",
                    "note": "Target slide count missing from case/task; choose and verify from the real task before final build."}
            if item not in missing:
                missing.append(item)
    result["missing_information"] = missing
    if not isinstance(result.get("uncertainty"), list):
        result["uncertainty"] = [] if result.get("uncertainty") is None else [str(result.get("uncertainty"))]
    result["output_contract_fields"] = fields
    result["required_contract_fields"] = required
    result["contract_schema_types"] = {name: expected_type(schema) for name, schema in schemas.items() if expected_type(schema)}
    for name in fields:
        result.setdefault(name, None)
    unresolved = [name for name in fields if result.get(name) is None]
    result["unresolved_contract_fields"] = unresolved
    result["contract_complete"] = not unresolved
    result["official_constraints"] = official
    result["official_constraint_sources"] = official_sources
    result["input_provenance"] = {"case_sha256": sha256(case_path), "task_sha256": sha256(task_path),
                                  "inputs": inventory(Path(case_path).parent, exclude=[output_dir])}
    result["result_initialized_utc"] = result.get("result_initialized_utc", now())
    dump_result(result_path, result)
    return result


def inspect(case_path, task_path, output_path):
    case = load_json(case_path)
    task = Path(task_path).read_text(encoding="utf-8-sig")
    fields, required, schemas, root = contract_spec(case)
    official, sources, uncertainties = discover_official(case, task)
    context = {"case": case, "case_id": str(case.get("case_id", case.get("id", ""))), "task_text": task,
               "output_contract_fields": fields, "output_contract_schemas": schemas,
               "required_contract_fields": required, "raw_output_contract": root,
               "official_draft": official, "official_draft_sources": sources,
               "official_draft_uncertainties": uncertainties,
               "input_files": inventory(Path(case_path).parent),
               "case_sha256": sha256(case_path), "task_sha256": sha256(task_path),
               "instruction": "Use actual materials and revise/verify outputs; examples are never case answers."}
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    Path(output_path).write_text(json.dumps(context, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"case_id": context["case_id"], "contract_fields": fields, "required": required,
                      "official_draft": official, "input_count": len(context["input_files"])}, ensure_ascii=False))
    return context


def explicit_artifact(result, name):
    artifacts = result.get("artifacts")
    if isinstance(artifacts, dict) and name in artifacts:
        value = artifacts[name]
        if isinstance(value, str):
            return value
        if isinstance(value, dict):
            for key in ("path", "file", "relative_path"):
                if isinstance(value.get(key), str):
                    return value[key]
    return None


def artifact_link(result, name, output_dir):
    explicit = explicit_artifact(result, name)
    if explicit:
        candidate = Path(output_dir) / explicit
        if candidate.is_file():
            return candidate.relative_to(output_dir).as_posix()
    aliases = {"presentation": "presentation", "editable_presentation": "presentation", "deck": "presentation",
               "rendered_pdf": "rendered/presentation", "pdf": "rendered/presentation", "verification": "verification",
               "render_report": "render-result", "history": "history", "slide_diff": "slide-diff", "evidence_map": "evidence-map",
               "format": "format-report", "format_report": "format-report", "format_audit": "format-report",
               "format_audit_report": "format-report", "format_verification": "format-report",
               "format_report_json": "format-report", "format_audit_json": "format-report",
               "page_report": "page-report", "outline": "outline", "visual_review": "visual-review",
               "speaker_notes": "speaker-notes", "change_log": "change-log"}
    stems = [name]
    for suffix in ("_path", "_file", "_output", "_artifact"):
        if name.endswith(suffix):
            stems.append(name[:-len(suffix)])
    stems = [aliases.get(stem, stem) for stem in stems]
    for stem in stems:
        for extension in EXTENSIONS:
            candidate = Path(output_dir) / (stem + extension)
            if candidate.is_file() and candidate.name != "result.json":
                return candidate.resolve().relative_to(Path(output_dir).resolve()).as_posix()
    return None


def _is_path_string(value):
    return isinstance(value, str) and bool(value.strip())


def _normalise_curated(value, output_dir, schema):
    kind = expected_type(schema)
    output_dir = Path(output_dir)
    if isinstance(value, str) and (output_dir / value).is_file():
        return _rel(output_dir, output_dir / value)
    if isinstance(value, str):
        candidate = Path(value)
        if candidate.is_file():
            try:
                return candidate.resolve().relative_to(output_dir.resolve()).as_posix()
            except ValueError:
                return value
    if kind == "string" and isinstance(value, (dict, list)):
        # Keep JSON-serializable but string field must not point at an object.
        if isinstance(value, dict) and isinstance(value.get("path"), str):
            return value["path"]
    if kind == "array" and isinstance(value, dict) and isinstance(value.get("path"), str):
        return [value]
    return value


def _build_context(output_dir, case, task_text, result):
    output_dir = Path(output_dir)
    verification, format_report, visual, checks = _verification_summary(output_dir)
    deck = _deck_summary(output_dir)
    gold = _page_gold(output_dir)
    render = _read_if(output_dir / "render-result.json", {}) or {}
    official, _, _ = discover_official(case, task_text)
    files = {path.relative_to(output_dir).as_posix(): path for path in output_dir.rglob("*") if path.is_file()}
    pngs = sorted(rel for rel in files if rel.startswith("rendered/") and rel.endswith(".png"))
    ctx = {"output_dir": output_dir, "case": case, "result": result, "deck": deck, "gold": gold,
           "verification": verification, "format_report": format_report, "visual": visual, "checks": checks,
           "render": render, "official": official, "files": files, "pngs": pngs,
           "outline": _read_if(output_dir / "outline.json", {}) or {},
           "page_report": _read_if(output_dir / "page-report.json", {}) or {},
           "change_log": _read_if(output_dir / "change-log.json", {}) or {},
           "evidence_map": _read_if(output_dir / "evidence-map.json", {}) or {},
           "has_deck": (output_dir / "presentation.pptx").is_file(),
           "has_pdf": (output_dir / "rendered" / "presentation.pdf").is_file(),
            "curation": _read_if(output_dir / "curation-report.json", None)}
    return ctx


def _curation_gate(ctx):
    """Auto-drafted pages workflows must prove Agent curation before `complete`.

    The low-level hand-authored plan/spec workflow has no curation-report.json and is
    agent-authored by definition, so the gate is not_requested there.
    """
    report = ctx.get("curation")
    if not isinstance(report, dict):
        return {"applicable": False, "ok": True, "status": "not_requested"}
    unresolved = report.get("unresolved_pages") or []
    draft = bool(report.get("draft", True))
    ok = (not draft) and not unresolved
    return {"applicable": True, "ok": ok,
            "status": "curated" if ok else "awaiting_agent_curation",
            "unresolved_pages": unresolved, "draft": draft}


def _visual_gate(visual, deck_sha, pdf_sha):
    """`complete` requires an actual Agent review of every rendered page.

    Automated technical_pass alone is intentionally insufficient: it only proves
    render existence/hash consistency, not that a reviewer opened the pages.
    """
    if not isinstance(visual, dict) or deck_sha is None:
        return False
    return (visual.get("status") == "agent_reviewed_pass"
            and visual.get("manual_visual_inspection") is True
            and visual.get("all_pages_opened") is True
            and visual.get("deck_sha256") == deck_sha
            and visual.get("pdf_sha256") == pdf_sha)


def _evidence_list(ctx):
    records = []
    for name, label in (("evidence-map.json", "source-to-slide evidence map"),
                        ("page-gold.json", "page-gold evidence bindings"),
                        ("format-report.json", "template/format audit report"),
                        ("verification.json", "independent verification report")):
        path = ctx["output_dir"] / name
        if path.is_file():
            records.append({"path": name, "kind": label, "sha256": sha256(path)})
    return records


def _verification_list(ctx):
    items = []
    for name, label in (("verification.json", "revision/rendering verification"),
                        ("format-report.json", "template format audit"),
                        ("visual-review.json", "rendered page review"),
                        ("render-result.json", "actual render inventory")):
        path = ctx["output_dir"] / name
        if path.is_file():
            data = _read_if(path, {}) or {}
            items.append({"path": name, "kind": label, "status": data.get("status"),
                          "sha256": sha256(path)})
    return items


def _slides_list(ctx):
    return [{"index": index, "slide_id": item.get("slide_id"), "layout": item.get("layout"),
             "title": item.get("title", ""), "claim": item.get("claim"),
             "speaker_notes": item.get("notes", ""), "evidence_count": item.get("evidence_count")}
            for index, item in enumerate(ctx["outline"].get("slides", []), 1)]


def contract_value(name, schema, ctx):
    """Map a dynamic official field to a verified artifact/value when determinable."""
    norm = re.sub(r"[^a-z0-9]+", "_", str(name).strip().lower()).strip("_")
    output_dir = ctx["output_dir"]
    kind = expected_type(schema)
    deck = ctx["deck"]

    def file_value(*names):
        for candidate in names:
            path = output_dir / candidate
            if path.is_file():
                return candidate
        return None

    def object_or_path(json_name, fallback=None):
        path = output_dir / json_name
        if kind == "object":
            return _read_if(path, fallback if fallback is not None else None)
        if kind == "array":
            data = _read_if(path, fallback)
            return data if isinstance(data, list) else ([data] if data is not None else None)
        return json_name if path.is_file() else None

    basic = {
        "case_id": str(ctx["case"].get("case_id", ctx["case"].get("id", ""))),
        "status": ctx["result"].get("status"),
        "case_status": ctx["result"].get("case_status"),
        "parse": ctx["result"].get("parse"),
        "parse_status": (ctx["result"].get("parse") or {}).get("status") if isinstance(ctx["result"].get("parse"), dict) else None,
        "verification_status": ctx["verification"].get("status"),
        "contract_complete": ctx["result"].get("contract_complete"),
    }
    if norm in basic and basic[norm] is not None:
        return basic[norm]
    if norm in {"slide_count", "slides_count", "page_count", "pages_count", "number_of_slides", "target_slide_count", "actual_slide_count", "n_slides"}:
        if deck.get("slide_count") is not None:
            return deck["slide_count"]
    if norm in {"audience", "target_audience"}:
        return ctx["official"].get("audience")
    if norm in {"language", "talk_language"}:
        return ctx["official"].get("language")
    if norm in {"duration_minutes", "time_minutes", "minutes"}:
        return ctx["official"].get("time_minutes")
    if norm in {"duration_seconds", "time_seconds"}:
        value = ctx["official"].get("time_minutes")
        return int(value * 60) if isinstance(value, (int, float)) else None
    if norm in {"slide_width_in", "width_in"} and deck.get("slide_width_emu"):
        return round(deck["slide_width_emu"] / 914400.0, 4)
    if norm in {"slide_height_in", "height_in"} and deck.get("slide_height_emu"):
        return round(deck["slide_height_emu"] / 914400.0, 4)
    if norm in {"presentation", "presentation_path", "pptx", "pptx_path", "deck", "deck_path", "editable_presentation",
                "editable_deck", "artifact", "artifact_path", "output_presentation", "output_deck", "file", "output_file"}:
        value = file_value("presentation.pptx", "presentation.pdf")
        if value and "pdf" in norm and not value.endswith(".pdf"):
            value = file_value("rendered/presentation.pdf")
        if kind == "object" and value == "presentation.pptx" and ctx["has_deck"]:
            return {"path": value, "sha256": sha256(output_dir / value), "editable": True,
                    "slide_count": deck.get("slide_count")}
        return value
    if "pdf" in norm and any(token in norm for token in ("pdf", "render", "export", "preview")):
        if norm in {"render_report", "render_result", "render_json"}:
            return object_or_path("render-result.json")
        value = file_value("rendered/presentation.pdf")
        if kind == "object" and value:
            return {"path": value, "sha256": sha256(output_dir / value), "pages": len(ctx["pngs"])}
        return value
    if any(token in norm for token in ("preview", "png", "slide_image", "page_image", "thumbnail", "screenshot")):
        if kind in {"string", None}:
            return "rendered" if ctx["pngs"] else None
        if array_item_type(schema) in {"string", None} and isinstance(schema, dict) and schema.get("items") is not None:
            return list(ctx["pngs"]) or None
        return [{"path": item, "sha256": sha256(output_dir / item)} for item in ctx["pngs"]] or None
    if any(token in norm for token in ("visual", "review", "inspection")):
        if norm in {"review", "visual_review", "visual_review_path", "visual_review_report", "visual_inspection"}:
            return object_or_path("visual-review.json")
    if "chart" in norm and any(token in norm for token in ("asset", "preserv", "inventory", "report", "native")):
        chart_report = _read_if(output_dir / "chart-assets.json", {}) or {}
        if kind == "boolean" or norm.endswith("_preserved") or "preserved" in norm:
            if not chart_report.get("chart_count"):
                return bool(ctx["verification"].get("status") == "passed")
            return bool(chart_report.get("all_native_charts_preserved"))
        return object_or_path("chart-assets.json")
    if norm in {"claim_evidence", "claim_and_evidence", "claim_evidence_map", "claims_evidence",
                "claim_evidence_path", "claims_evidence_path"}:
        if kind == "array":
            data = _read_if(output_dir / "claim-evidence.json", {})
            if isinstance(data, dict) and isinstance(data.get("claims"), list):
                return data["claims"]
        return object_or_path("claim-evidence.json")
    if norm in {"citation_audit", "citation_validation", "citation_check", "citation_integrity",
                "citation_audit_path", "citation_audit_report"} or (
            "citation" in norm and any(token in norm for token in ("audit", "check", "validation"))):
        return object_or_path("citation-audit.json")
    if norm in {"preservation", "preservation_report", "template_preservation", "preservation_path"} or \
            any(token in norm for token in ("_preserved", "surgical_integrity", "untouched_slides")):
        preservation = _read_if(output_dir / "preservation.json", {}) or {}
        if kind == "boolean" or norm.endswith("_preserved") or norm in {"surgical_integrity"}:
            if "template" in norm or "master" in norm or "theme" in norm or "layout" in norm:
                return bool(preservation.get("all_template_structures_preserved"))
            if "slide" in norm or "untouched" in norm or "surgical" in norm:
                return bool(preservation.get("surgical_scope_preserved"))
            return bool(preservation.get("all_template_structures_preserved") and preservation.get("surgical_scope_preserved"))
        return object_or_path("preservation.json")
    if norm in {"geometry_report", "geometry_consistency", "batch_consistency", "position_check",
                "geometry_audit", "layout_geometry_consistency", "geometry_report_path",
                "geometry_consistency_report"} or any(
            token in norm for token in ("consistency", "position_check", "geometry_report", "geometry_audit")):
        geometry = _read_if(output_dir / "geometry-report.json", {}) or {}
        if kind == "boolean" or norm.endswith("_consistency"):
            if norm == "batch_consistency":
                return bool(geometry.get("batch_consistency"))
            return bool(geometry.get("all_pass"))
        return object_or_path("geometry-report.json")
    if norm in {"run_log", "execution_log", "execution_metrics", "run_metrics", "run_report",
                "run_log_path", "execution_log_path"}:
        return object_or_path("run-log.json")
    if norm in {"comparison", "before_after", "before_after_comparison", "comparison_report",
                "comparison_path", "before_after_path"}:
        return object_or_path("comparison.json")
    if norm in {"source_index", "source_materials", "source_index_path", "input_index", "source_index_report"}:
        return object_or_path("source-index.json")
    if any(token in norm for token in ("evidence", "citation", "source_map", "citation_map", "evidence_map")):
        if norm in {"evidence", "evidence_list", "evidence_records"} and kind == "array":
            if array_item_type(schema) == "string":
                return [item["path"] for item in _evidence_list(ctx)]
            return _evidence_list(ctx)
        path = file_value("evidence-map.json", "page-gold.json")
        if kind == "object":
            return _read_if(output_dir / "evidence-map.json", _read_if(output_dir / "page-gold.json")) if path else None
        if kind == "array":
            return _evidence_list(ctx) if ctx["evidence_map"] else None
        return path
    if norm in {"format_report", "format_audit", "format_report_path", "format_audit_path",
                "format_audit_report", "format_report_json", "format_audit_json"}:
        return object_or_path("format-report.json")
    if any(token in norm for token in ("verification", "verification_checks", "check", "checks", "audit")):
        if norm in {"verification", "verification_report", "verification_path", "verification_json"}:
            return object_or_path("verification.json")
        if norm in {"checks", "verification_checks", "checks_list", "audit_results"} and kind == "array":
            return _verification_list(ctx)
        if norm in {"format_audit", "format_report", "format_report_path", "template_audit", "template_map",
                    "template_integrity", "layout_map", "layout_audit", "format_map"}:
            return object_or_path("format-report.json")
        if norm in {"verification_status", "verification_state"}:
            return ctx["verification"].get("status")
        return object_or_path("verification.json")
    if norm in {"format_report", "format_audit", "format_audit_report", "report", "audit_report"}:
        return object_or_path("format-report.json")
    if any(token in norm for token in ("layout_map", "template_map", "template_integrity", "geometry_map", "geometry_audit")):
        return object_or_path("format-report.json")
    if any(token in norm for token in ("page_report", "page_gold", "pages_report", "slide_report")):
        if "page_gold" in norm:
            if kind == "array":
                data = _read_if(output_dir / "page-gold.json", {})
                if isinstance(data, dict) and isinstance(data.get("pages"), list):
                    return data["pages"]
            return object_or_path("page-gold.json")
        if norm in {"pages", "slides", "outline", "deck_outline", "slide_plan", "page_list"} and kind == "array":
            return _slides_list(ctx)
        if kind == "array" and "page" in norm:
            data = _read_if(output_dir / "page-report.json", {})
            if isinstance(data, dict) and isinstance(data.get("pages"), list):
                return data["pages"]
            return _slides_list(ctx)
        return object_or_path("page-report.json")
    if norm in {"pages", "slides", "outline", "deck_outline", "outline_pages", "slide_list", "page_list", "deck_plan"}:
        if kind == "array":
            return _slides_list(ctx)
        return object_or_path("outline.json")
    if any(token in norm for token in ("speaker", "notes", "script")):
        note_records = [{"index": i, "slide_id": s.get("slide_id"), "title": s.get("title", ""),
                         "notes": s.get("speaker_notes", "")} for i, s in enumerate(ctx["outline"].get("slides", []), 1)]
        if kind == "array":
            if array_item_type(schema) == "string":
                return [item["notes"] for item in note_records]
            return note_records
        if kind == "object":
            return {"path": "speaker-notes.md", "slides": note_records}
        return object_or_path("speaker-notes.md")
    if any(token in norm for token in ("change_log", "changelog", "changes", "revision_log", "version_history", "versions")):
        if norm in {"change_log", "changelog", "changes", "change_records", "change_history"}:
            return object_or_path("change-log.json") if kind in {"object", "string", None} else _read_if(output_dir / "change-log.json", {}).get("revisions")
        return object_or_path("change-log.json")
    if any(token in norm for token in ("diff", "comparison", "compare")):
        return object_or_path("comparison.json" if "comparison" in norm or "compare" in norm else "slide-diff.json",
                              _history(output_dir))
    if any(token in norm for token in ("history", "revision_lineage")):
        return object_or_path("history.json")
    if norm in {"missing_information", "missing_info", "missing_items", "gaps", "unresolved_fields",
                "unresolved_contract_fields", "missing_fields", "missing_artifacts"}:
        values = ctx["result"].get("missing_information") or ctx["result"].get("unresolved_contract_fields") or []
        if kind == "string":
            return json.dumps(values, ensure_ascii=False) if values else None
        return values if values else None
    if norm in {"uncertainty", "uncertainties", "limitations", "caveats", "uncertainty_notes"}:
        values = ctx["result"].get("uncertainty", [])
        if kind == "string":
            return "; ".join(str(item) for item in values) if values else None
        return values if values else None
    if any(token in norm for token in ("render", "export_result", "export")):
        return object_or_path("render-result.json")
    if any(token in norm for token in ("timing", "elapsed", "duration_actual", "seconds_elapsed",
                                        "time_allocation", "speaking_time")):
        timing = _read_if(output_dir / "timing.json", {}) or {}
        if kind == "array":
            return timing.get("slides") if timing else None
        if kind == "object":
            return timing or None
        if kind in {"integer", "number"}:
            return timing.get("total_seconds") if "second" in norm else timing.get("total_minutes")
        return "timing.json" if timing else None
    if norm in {"input_provenance", "provenance", "source_provenance"}:
        return ctx["result"].get("input_provenance") if kind != "array" else ctx["result"].get("input_provenance", {}).get("inputs")
    if any(token in norm for token in ("provenance", "input_file", "input_source", "source_files", "source_materials")):
        return ctx["result"].get("input_provenance")
    if any(token in norm for token in ("template", "starting_deck", "source_deck", "target_template")) and kind != "array":
        # Input template identity; do not pretend a missing file is output.
        for item in ctx["result"].get("input_provenance", {}).get("inputs", []):
            if str(item.get("path", "")).endswith((".pptx", ".potx")) and "template" in norm:
                return item.get("path")
        for item in ctx["result"].get("input_provenance", {}).get("inputs", []):
            if str(item.get("path", "")).endswith((".pptx", ".potx")):
                return item.get("path")
    if any(token in norm for token in ("presentation", "pptx", "deck", "artifact", "output")):
        return file_value("presentation.pptx")
    if any(token in norm for token in ("json", "report")) and kind == "string":
        return None
    return None


def finalize(case_path, task_path, output_dir, contract_values=None, strict=False):
    output_dir = Path(output_dir)
    case = load_json(case_path)
    case_id = str(case.get("case_id", case.get("id", "")))
    if not case_id:
        raise ValueError("case.json requires case_id or id")
    result_path = output_dir / "result.json"
    result = load_json(result_path) if result_path.is_file() else init_result(case_path, task_path, output_dir)
    if result.get("case_id") is not None and str(result["case_id"]) != case_id:
        raise ValueError("case_id mismatch between result.json and case.json")
    task_text = Path(task_path).read_text(encoding="utf-8-sig")
    materialize_reports(case_path, task_path, output_dir, make_visual=True)
    fields, required, schemas, _ = contract_spec(case)
    curated, curated_source = _contract_values_file(case_path, output_dir, contract_values)
    result["case_id"] = case_id
    result.setdefault("schema", "academic-ppt-result/2")
    result.setdefault("parse", {"status": "ok", "source": "stdlib json", "warnings": []})
    ctx = _build_context(output_dir, case, task_text, result)
    unresolved = []
    for name in fields:
        current = result.get(name)
        if current is not None and not (isinstance(current, (list, dict, str)) and len(current) == 0):
            # Preserve real Agent/tool values, but normalise a path into output dir.
            result[name] = _normalise_curated(current, output_dir, schemas.get(name))
            continue
        if name in curated and curated[name] is not None:
            result[name] = _normalise_curated(curated[name], output_dir, schemas.get(name))
            continue
        value = contract_value(name, schemas.get(name), ctx)
        if value is not None:
            result[name] = value
        elif name in SPECIAL_METADATA:
            # Filled deterministically below after missing/uncertainty are reconciled.
            result[name] = [] if isinstance(current, list) else current
        else:
            if current is None:
                result[name] = None
            unresolved.append(name)
    result["unresolved_contract_fields"] = unresolved
    if required and any(result.get(name) is None for name in required):
        for name in required:
            if result.get(name) is None and name not in unresolved:
                unresolved.append(name)
        result["unresolved_contract_fields"] = unresolved
    result["required_contract_fields"] = required
    result["contract_complete"] = not unresolved
    result["contract_values_source"] = curated_source
    result["output_contract_fields"] = fields
    result["contract_schema_types"] = {n: expected_type(s) for n, s in schemas.items() if expected_type(s)}
    # Standard structured fields, always derived from actual files.
    result["artifact"] = result.get("artifact") or ("presentation.pptx" if ctx["has_deck"] else None)
    result["evidence"] = _evidence_list(ctx) if (ctx["evidence_map"] or ctx["gold"]) else []
    result["verification"] = _verification_list(ctx) if (ctx["verification"] or ctx["format_report"] or ctx["visual"]) else []
    result["change_log"] = (result.get("change_log") if isinstance(result.get("change_log"), list) and result.get("change_log")
                            else ctx["change_log"].get("revisions", []))
    result["visual_review"] = (result.get("visual_review") if isinstance(result.get("visual_review"), (dict, str)) and result.get("visual_review")
                               else ("visual-review.json" if (output_dir / "visual-review.json").is_file() else None))
    result["speaker_notes"] = result.get("speaker_notes") or ("speaker-notes.md" if (output_dir / "speaker-notes.md").is_file() else None)
    # Live status derived from actual verification and visual review hashes.
    verification = ctx["verification"]
    visual = ctx["visual"]
    deck_sha = sha256(output_dir / "presentation.pptx") if ctx["has_deck"] else None
    pdf_sha = sha256(output_dir / "rendered/presentation.pdf") if ctx["has_pdf"] else None
    verification_ok = verification.get("status") == "passed"
    visual_ok = _visual_gate(visual, deck_sha, pdf_sha)
    curation = _curation_gate(ctx)
    result["curation_status"] = curation.get("status")
    result["verification_status"] = verification.get("status", "missing")
    result["visual_review_status"] = visual.get("status", "missing")
    if not verification_ok:
        result["status"] = "failed" if str(verification.get("status", "")).lower() == "failed" else "partial"
        result["case_status"] = "failed" if result["status"] == "failed" else "incomplete"
    elif not ctx["has_deck"] or not ctx["has_pdf"]:
        result["status"] = "partial"
        result["case_status"] = "incomplete"
    elif not visual_ok:
        result["status"] = "partial"
        result["case_status"] = "incomplete"
    elif not curation["ok"]:
        result["status"] = "partial"
        result["case_status"] = "incomplete"
    elif unresolved:
        result["status"] = "partial"
        result["case_status"] = "incomplete"
    else:
        result["status"] = "passed"
        result["case_status"] = "complete"
    if result["case_status"] == "complete" and not ctx["has_deck"]:
        result["case_status"] = "incomplete"
        result["status"] = "partial"
    result["pipeline_status"] = result.get("pipeline_status") or ("complete technical revision/render pipeline" if result["status"] == "passed" else "partial technical pipeline")
    if result["status"] == "partial" and result.get("pipeline_status") == "initialized early partial result before slide workflow completion":
        result["pipeline_status"] = "partial technical pipeline"
    if result["status"] == "partial" and verification_ok and ctx["has_deck"] and ctx["has_pdf"]:
        if not curation["ok"]:
            result["pipeline_status"] = "awaiting_agent_curation"
        elif not visual_ok:
            result["pipeline_status"] = "awaiting_agent_visual_review"
    # Preserve structured uncertainties; append unresolved contract fields and review issues.
    uncertainty = result.get("uncertainty")
    if not isinstance(uncertainty, list):
        uncertainty = [] if uncertainty is None else [str(uncertainty)]
    if unresolved:
        note = "Unresolved official output_contract fields: " + ", ".join(unresolved)
        if note not in uncertainty:
            uncertainty.append(note)
    for issue in visual.get("issues", []) if isinstance(visual, dict) else []:
        if issue not in uncertainty:
            uncertainty.append(issue)
    for issue in verification.get("issues", []) if isinstance(verification, dict) else []:
        detail = issue.get("detail") if isinstance(issue, dict) else str(issue)
        if detail and detail not in uncertainty:
            uncertainty.append(detail)
    deduped, seen_uncertainty = [], set()
    for item in uncertainty:
        key = json.dumps(item, ensure_ascii=False, sort_keys=True) if isinstance(item, (dict, list)) else str(item)
        if key not in seen_uncertainty:
            seen_uncertainty.add(key)
            deduped.append(item)
    result["uncertainty"] = deduped
    missing = result.get("missing_information")
    if not isinstance(missing, list):
        missing = []
    for name in unresolved:
        note = {"category": "unresolved_contract_field", "field": name,
                "note": "No verified value/artifact could be bound at finalize time."}
        if not any(isinstance(item, dict) and item.get("field") == name for item in missing):
            missing.append(note)
    if not ctx["has_deck"]:
        note = {"category": "missing_output", "field": "presentation.pptx", "note": "Actual editable PPTX is absent."}
        if note not in missing:
            missing.append(note)
    if not ctx["has_pdf"]:
        note = {"category": "missing_output", "field": "rendered/presentation.pdf", "note": "Actual rendered PDF is absent."}
        if note not in missing:
            missing.append(note)
    if not visual_ok and ctx["has_deck"]:
        note = {"category": "visual_review", "field": "visual-review.json",
                "note": ("Complete requires an Agent review with manual_visual_inspection=true, all_pages_opened=true "
                         "and matching deck/PDF hashes. Automated technical_pass alone is not completion: open every "
                         "rendered PNG, then run harbor_case.py review with --note and every --reviewed-file.")}
        if note not in missing:
            missing.append(note)
    if not curation["ok"]:
        note = {"category": "agent_curation", "field": "curation-report.json",
                "note": ("pages.json is still an uncurated auto draft or has pages with needs_source_review=true. "
                         "Curate narrative/evidence against the actual sources, set draft=false and clear every "
                         "needs_source_review flag, then rebuild."),
                "unresolved_pages": curation.get("unresolved_pages", [])}
        if note not in missing:
            missing.append(note)
    result["missing_information"] = missing
    # `missing_information` and `uncertainty` are both universal metadata and
    # possible dynamic contract fields.  They are now materialised as lists, so
    # resolve them instead of leaving self-referential "unresolved" entries.
    unresolved = [name for name in unresolved
                  if not (name in SPECIAL_METADATA and result.get(name) is not None)]
    result["unresolved_contract_fields"] = unresolved
    result["contract_complete"] = not unresolved
    verification_ok = verification.get("status") == "passed"
    visual_ok = _visual_gate(visual, deck_sha, pdf_sha)
    if verification_ok and ctx["has_deck"] and ctx["has_pdf"] and visual_ok and curation["ok"] and not unresolved:
        result["status"] = "passed"
        result["case_status"] = "complete"
    elif str(verification.get("status", "")).lower() == "failed":
        result["status"] = "failed"
        result["case_status"] = "failed"
    else:
        result["status"] = "partial"
        result["case_status"] = "incomplete"
    result["updated_utc"] = now()
    result["artifacts"] = [{"path": p.relative_to(output_dir).as_posix(), "bytes": p.stat().st_size, "sha256": sha256(p)}
                           for p in sorted(output_dir.rglob("*")) if p.is_file() and not p.is_symlink() and p.name != "result.json"]
    result["input_provenance"] = {"case_sha256": sha256(case_path), "task_sha256": sha256(task_path),
                                  "inputs": inventory(Path(case_path).parent, exclude=[output_dir])}
    dump_result(result_path, result)
    print(json.dumps({"case_id": case_id, "status": result.get("status"), "case_status": result.get("case_status"),
                      "contract_complete": result.get("contract_complete"),
                      "unresolved": unresolved, "verification_status": result.get("verification_status"),
                      "visual_review_status": result.get("visual_review_status"),
                      "artifact_count": len(result["artifacts"])}, ensure_ascii=False))
    if strict and (unresolved or result.get("status") != "passed"):
        return 1
    return 0 if result.get("status") == "passed" and not unresolved else 1


def selftest():
    with tempfile.TemporaryDirectory() as temp:
        root = Path(temp)
        case = root / "case.json"
        task = root / "task.md"
        case.write_text(json.dumps({"case_id": "synthetic", "output_contract": {
            "presentation_path": "string", "missing_field": "string", "page_count": "integer",
            "verification_report": "string"}}), encoding="utf-8")
        task.write_text("synthetic task; 10 slides; 12 minutes", encoding="utf-8")
        init_result(case, task, root)
        out = root / "out"
        out.mkdir()
        (out / "presentation.pptx").write_bytes(b"synthetic")
        (out / "verification.json").write_text(json.dumps({"status": "missing"}), encoding="utf-8")
        # Use root as output_dir for init skeleton consistency in this fixture.
        result = init_result(case, task, root)
        assert result["case_id"] == "synthetic" and result["status"] == "partial"
        assert result["presentation_path"] is None and result["missing_field"] is None
        assert result["case_status"] == "incomplete"
        result_path = root / "result.json"
        # finalize against a separate synthetic output with a minimal fake deck/verification
        case.write_text(json.dumps({"case_id": "synthetic", "output_contract": ["presentation_path", "missing_field"]}), encoding="utf-8")
        (out / "result.json").write_text(json.dumps({"case_id": "synthetic", "status": "passed", "initialized": "keep"}), encoding="utf-8")
        assert finalize(case, task, out) == 1
        final = load_json(out / "result.json")
        assert final["presentation_path"] == "presentation.pptx" and final["missing_field"] is None
        assert final["status"] == "partial" and final["verification_status"] == "missing"
        (out / "result.json").write_text(json.dumps({"case_id": "wrong"}), encoding="utf-8")
        try:
            finalize(case, task, out)
        except ValueError:
            pass
        else:
            raise AssertionError("case_id mismatch was accepted")
    print("HARBOR ADAPTER SELFTEST PASS: early skeleton, dynamic fields, PPTX binding, missing verification/partial, case mismatch rejection")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    for name in ("inspect", "init", "finalize", "review"):
        p = sub.add_parser(name)
        p.add_argument("--case", required=True)
        p.add_argument("--task", required=True)
        if name == "inspect":
            p.add_argument("--out", required=True)
        else:
            p.add_argument("--output-dir", required=True)
        if name == "init":
            p.add_argument("--force", action="store_true")
        if name == "finalize":
            p.add_argument("--contract-values")
            p.add_argument("--strict", action="store_true")
        if name == "review":
            p.add_argument("--auto", action="store_true", default=False,
                           help="Regenerate the deterministic technical audit only (never marks Agent review).")
            p.add_argument("--note", default="")
            p.add_argument("--reviewer", default="agent")
            p.add_argument("--status", default="agent_reviewed_pass",
                           choices=("agent_reviewed_pass", "issues_found", "technical_only"))
            p.add_argument("--reviewed-file", action="append", default=[])
            p.add_argument("--issue", action="append", default=[])
    p = sub.add_parser("selftest")
    args = parser.parse_args()
    if args.command == "inspect":
        inspect(args.case, args.task, args.out)
    elif args.command == "init":
        init_result(args.case, args.task, args.output_dir, force=args.force)
    elif args.command == "finalize":
        raise SystemExit(finalize(args.case, args.task, args.output_dir,
                                  contract_values=args.contract_values, strict=args.strict))
    elif args.command == "review":
        if args.auto:
            record = auto_review(args.case, args.task, args.output_dir, reviewer=args.reviewer)
        else:
            output_dir = Path(args.output_dir)
            deck = output_dir / "presentation.pptx"
            pdf = output_dir / "rendered" / "presentation.pdf"
            actual_pngs = sorted(p.relative_to(output_dir).as_posix()
                                 for p in (output_dir / "rendered").glob("*.png")) if (output_dir / "rendered").is_dir() else []
            reviewed = []
            for item in args.reviewed_file:
                candidate = Path(item)
                rel = candidate.as_posix()
                if not rel.startswith("rendered/"):
                    rel = "rendered/" + candidate.name
                full = output_dir / rel
                reviewed.append({"path": rel, "sha256": sha256(full) if full.is_file() else None})
            reviewed_paths = {item["path"] for item in reviewed}
            all_pages = bool(actual_pngs) and reviewed_paths == set(actual_pngs)
            issues = list(args.issue)
            if not all_pages:
                issues.append("Not every rendered PNG was reviewed: expected %d files, got %d matching paths."
                              % (len(actual_pngs), len(reviewed_paths & set(actual_pngs))))
            if not args.note.strip():
                issues.append("Empty --note: record which pages were opened and what was checked.")
            status = args.status
            if status == "agent_reviewed_pass" and issues:
                status = "issues_found"
            record = {"schema": "visual-review/1", "case_id": str(load_json(args.case).get("case_id", "")),
                      "status": status, "reviewer": args.reviewer,
                      "manual_visual_inspection": True, "all_pages_opened": all_pages,
                      "deck_sha256": sha256(deck) if deck.is_file() else None,
                      "pdf_sha256": sha256(pdf) if pdf.is_file() else None,
                      "reviewed_utc": now(), "expected_pages": actual_pngs,
                      "note": args.note, "reviewed_files": reviewed, "issues": issues,
                      "limitations": ["Reviewer-supplied record; deck/PDF hashes are recomputed at review time and re-checked at finalize."]}
            (output_dir / "visual-review.json").write_text(json.dumps(record, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(json.dumps({"visual_review_status": record.get("status"), "issues": len(record.get("issues", [])),
                          "review": str(Path(args.output_dir) / "visual-review.json")}, ensure_ascii=False))
    else:
        selftest()


if __name__ == "__main__":
    main()
