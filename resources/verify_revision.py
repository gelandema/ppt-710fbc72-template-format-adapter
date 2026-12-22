#!/usr/bin/env python3
"""Independently audit evidence, scoped edits, version history and real rendering."""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path

from format_audit import audit as audit_format
from pdf_tools import PDFDocument, tool_path
from png_tools import image_metrics, pixel_difference, read_png
from revision_core import (
    RevisionError, compact, core_semantics, deck_semantics, diff_semantics, dump,
    geometry_invariant_xml_sha256, load, norm, notes_text, numeric_tokens, object_hash,
    open_presentation, pdf_page_texts, resolve, sha, sha_bytes, validate_evidence,
    validate_notes_separation,
)
from revise_deck import history_entry_hash, protected_parts


def issue(issues, code, detail, severity="failed"):
    issues.append({"code": code, "detail": str(detail), "severity": severity})


def check(issues, condition, code, detail, severity="failed"):
    if not condition:
        issue(issues, code, detail, severity)


def relative_or_string(path, out):
    try:
        return str(Path(path).relative_to(out)).replace("\\", "/")
    except Exception:
        return str(path)


def open_zip(deck, issues):
    media, parts = [], {}
    try:
        with zipfile.ZipFile(deck) as archive:
            bad = archive.testzip()
            check(issues, bad is None, "zip_crc", "Corrupt ZIP member: %s" % bad)
            names = archive.namelist()
            duplicates = [name for name, count in Counter(names).items() if count > 1]
            check(issues, not duplicates, "zip_duplicate_parts", "Duplicate package parts found: %s" % duplicates[:5])
            check(issues, "[Content_Types].xml" in names and "ppt/presentation.xml" in names, "pptx_package", "Required editable PowerPoint package parts are absent.")
            media = [name for name in names if name.startswith("ppt/media/")]
            for name in names:
                if name.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/")) and name.endswith(".xml"):
                    parts[name] = sha_bytes(archive.read(name))
    except Exception as exc:
        issue(issues, "zip_open", exc)
    return media, parts


def scope_check(base_path, base_sem, current_sem, revision, issues):
    """Independent non-target shape boundary audit using stable IDs and XML/text/image semantics."""
    try:
        before_parts = protected_parts(base_path)
    except Exception as exc:
        issue(issues, "base_package_open", exc)
        return
    try:
        current_path = Path(revision["_current_deck"])
        after_parts = protected_parts(current_path)
    except Exception as exc:
        issue(issues, "current_package_open", exc)
        return
    for name, digest in before_parts.items():
        check(issues, after_parts.get(name) == digest, "template_part_changed", "Original master/layout/theme part changed: " + name)
    check(issues, [base_sem["slide_width"], base_sem["slide_height"]] == [current_sem["slide_width"], current_sem["slide_height"]], "slide_size", "Slide dimensions differ from revision base.")
    if revision.get("restore_version"):
        return
    permissions = revision.get("changes", {}).get("permissions", {})
    geometry_permissions = {tuple(item) for item in permissions.get("geometry_shapes", [])}
    before_xml, after_xml = {}, {}
    if geometry_permissions:
        try:
            before_prs = open_presentation(base_path)
            after_prs = open_presentation(current_path)
            before_xml = {(int(slide.slide_id), int(shape.shape_id)): geometry_invariant_xml_sha256(shape)
                          for slide in before_prs.slides for shape in slide.shapes}
            after_xml = {(int(slide.slide_id), int(shape.shape_id)): geometry_invariant_xml_sha256(shape)
                         for slide in after_prs.slides for shape in slide.shapes}
        except Exception as exc:
            issue(issues, "geometry_scope_reopen", exc)
            return
    before = {s["slide_id"]: s for s in base_sem["slides"]}
    after = {s["slide_id"]: s for s in current_sem["slides"]}
    added = set(permissions.get("added_slides", []))
    deleted = set(permissions.get("deleted_slides", []))
    check(issues, set(after) - set(before) == added, "undeclared_slide_add", "Added slide IDs differ from explicit add_slide operations.")
    check(issues, set(before) - set(after) == deleted, "undeclared_slide_delete", "Deleted slide IDs differ from explicit delete_slide operations.")
    for slide_id in set(before) & set(after):
        a, b = before[slide_id], after[slide_id]
        check(issues, a["layout_partname"] == b["layout_partname"], "layout_relation", "Existing slide %s changed its layout relation." % slide_id)
        check(issues, not (a["notes"] != b["notes"] and slide_id not in permissions.get("notes_slides", [])), "notes_out_of_scope", "Non-target notes changed on slide_id %s." % slide_id)
        am = {s["shape_id"]: s for s in a["shapes"]}
        bm = {s["shape_id"]: s for s in b["shapes"]}
        allowed_text = {sid for sid0, sid in permissions.get("visible_shapes", []) if sid0 == slide_id}
        allowed_geometry = {sid for sid0, sid in geometry_permissions if sid0 == slide_id}
        allowed_changed = allowed_text | allowed_geometry
        allowed_inserted = {sid for sid0, sid in permissions.get("inserted_shapes", []) if sid0 == slide_id}
        changed = {sid for sid in set(am) & set(bm) if am[sid] != bm[sid]}
        check(issues, not (changed - allowed_changed), "shape_out_of_scope", "Changed non-target shapes on slide_id %s: %s" % (slide_id, sorted(changed - allowed_changed)))
        check(issues, not (set(am) - set(bm)), "shape_deleted", "Shapes were deleted outside delete_slide on slide_id %s." % slide_id)
        check(issues, not ((set(bm) - set(am)) - allowed_inserted), "shape_inserted_out_of_scope", "Undeclared shapes appeared on slide_id %s." % slide_id)
        for sid in changed & allowed_changed:
            if sid in allowed_geometry:
                check(issues, sid not in allowed_text, "geometry_text_permission_overlap",
                      "Text and geometry target the same shape on slide_id %s shape_id %s; split revisions." % (slide_id, sid))
                ptype = am[sid].get("placeholder", {}).get("type", "")
                check(issues, not any(fixed in ptype for fixed in ("FOOTER", "SLIDE_NUMBER", "HEADER", "DATE")),
                      "fixed_template_geometry", "Fixed template geometry was targeted on slide_id %s shape_id %s." % (slide_id, sid))
                ignored = {"bbox_emu", "position_hash", "xml_sha256", "expected_shape_hash"}
                for key in sorted(set(am[sid]) | set(bm[sid])):
                    if key not in ignored:
                        check(issues, am[sid].get(key) == bm[sid].get(key), "geometry_non_bbox_drift",
                              "Geometry operation changed %s on slide_id %s shape_id %s." % (key, slide_id, sid))
                check(issues, before_xml.get((slide_id, sid)) == after_xml.get((slide_id, sid)), "geometry_non_bbox_xml",
                      "Geometry operation changed non-geometry target XML/style/xfrm state on slide_id %s shape_id %s." % (slide_id, sid))
                continue
            for key in ("shape_id", "name", "shape_type", "bbox_emu", "rotation", "is_placeholder", "image_sha256"):
                check(issues, am[sid].get(key) == bm[sid].get(key), "target_geometry_or_identity", "A text edit changed %s on slide_id %s shape_id %s." % (key, slide_id, sid))
        for shape in a["shapes"]:
            ptype = shape.get("placeholder", {}).get("type", "")
            if any(fixed in ptype for fixed in ("FOOTER", "SLIDE_NUMBER", "HEADER", "DATE")):
                check(issues, bm.get(shape["shape_id"]) == shape, "fixed_template_changed", "Fixed template placeholder changed on slide_id %s." % slide_id)


def audit_history(out, spec, current_deck, issues):
    history_path = out / "history.json"
    if not history_path.is_file():
        issue(issues, "history_missing", "history.json is required.")
        return None, None, None, None
    history = load(history_path)
    entries = history.get("entries", [])
    check(issues, isinstance(entries, list) and bool(entries), "history_empty", "No revision history is available.")
    previous_hash = None
    previous_entry = None
    latest_base_path = Path(spec["base_deck"])
    cache = {}
    for index, entry in enumerate(entries, 1):
        check(issues, entry.get("id") == "v%03d" % index, "version_id_chain", "Version IDs must be contiguous and ordered at v%03d." % index)
        expected_parent = previous_entry["id"] if previous_entry else None
        check(issues, entry.get("parent") == expected_parent, "version_parent_chain", "Parent mismatch at %s." % entry.get("id"))
        check(issues, entry.get("chain_hash") == history_entry_hash(entry, previous_hash), "version_chain_tamper", "History chain hash mismatch at %s." % entry.get("id"))
        snapshot = out / entry.get("snapshot", "missing")
        check(issues, snapshot.is_file(), "snapshot_missing", str(snapshot))
        if not snapshot.is_file():
            previous_hash = entry.get("chain_hash")
            previous_entry = entry
            continue
        check(issues, sha(snapshot) == entry.get("snapshot_sha256"), "snapshot_tamper", "Snapshot hash mismatch: %s" % snapshot)
        for hash_field, relative_field in (("revision_sha256", "revision"), ("revision_spec_sha256", "spec"), ("slide_diff_sha256", "diff"), ("page_gold_sha256", "gold")):
            path = out / entry.get(relative_field, "missing")
            check(issues, path.is_file() and sha(path) == entry.get(hash_field), "version_metadata_tamper", "Missing/altered version file: %s" % path)
        try:
            semantics = deck_semantics(open_presentation(snapshot))
            cache[entry["id"]] = semantics
            core_hash = object_hash(core_semantics(semantics))
            check(issues, core_hash == entry.get("core_sha256"), "restore_or_core_tamper", "Core semantic hash mismatch at %s." % entry["id"])
            stored_revision_for_count = load(out / entry["revision"])
            clearing_intermediate = (index < len(entries) and stored_revision_for_count.get("intermediate_template_clearing") is True and
                                     len(semantics["slides"]) <= entry.get("official", {}).get("target_slide_count", 0))
            check(issues, len(semantics["slides"]) == entry.get("official", {}).get("target_slide_count") or clearing_intermediate,
                  "version_slide_count", "Official slide count differs at %s." % entry["id"])
            if index == 1:
                revision = load(out / entry["revision"])
                base_path = Path(revision["source"]["base_deck"])
                check(issues, base_path.is_file() and sha(base_path) == revision["source"]["base_deck_sha256"], "base_source_hash", "Original first base deck is missing/changed.")
                base_sem = deck_semantics(open_presentation(base_path))
            else:
                base_path = out / previous_entry["snapshot"]
                base_sem = cache.get(previous_entry["id"]) or deck_semantics(open_presentation(base_path))
            check(issues, sha(base_path) == entry.get("base_deck_sha256"), "entry_base_hash", "Entry base hash mismatch at %s." % entry["id"])
            stored_diff = load(out / entry["diff"])
            computed = diff_semantics(base_sem, semantics)
            for key in ("base_slide_count", "current_slide_count", "base_order", "current_order", "pages"):
                check(issues, stored_diff.get(key) == computed.get(key), "slide_diff_tamper", "Stored per-page diff differs from independent comparison at %s field %s." % (entry["id"], key))
            check(issues, stored_diff.get("current_sha256") == entry.get("snapshot_sha256") and stored_diff.get("base_sha256") == entry.get("base_deck_sha256"), "diff_hashes", "Diff endpoint hashes mismatch at %s." % entry["id"])
            revision = load(out / entry["revision"])
            revision["_current_deck"] = str(snapshot)
            scope_check(base_path, base_sem, semantics, revision, issues)
            if entry.get("restore_version"):
                target = entry["restore_version"]
                check(issues, target in cache, "restore_target", "Restore target missing at %s." % entry["id"])
                if target in cache:
                    check(issues, object_hash(core_semantics(semantics)) == object_hash(core_semantics(cache[target])), "restore_semantics", "Restored core structure/content differs from %s." % target)
                    check(issues, entry.get("snapshot_sha256") == entries[int(target[1:]) - 1].get("snapshot_sha256"), "restore_snapshot_identity", "Restored file bytes differ from target old snapshot.")
            latest_base_path = base_path
        except Exception as exc:
            issue(issues, "version_reopen_or_audit", "%s: %s" % (entry.get("id"), exc))
        previous_hash = entry.get("chain_hash")
        previous_entry = entry
    if entries:
        check(issues, history.get("head_chain_hash") == entries[-1].get("chain_hash"), "history_head", "history head_chain_hash mismatch.")
        check(issues, current_deck.is_file() and sha(current_deck) == entries[-1].get("snapshot_sha256"), "current_not_tip", "Current deck is not the immutable history tip.")
        for current_name, entry_name in (("revision.json", "revision"), ("revision-spec.json", "spec"), ("slide-diff.json", "diff"), ("page-gold.json", "gold")):
            path = out / current_name
            check(issues, path.is_file() and sha(path) == entries[-1].get({"revision": "revision_sha256", "spec": "revision_spec_sha256", "diff": "slide_diff_sha256", "gold": "page_gold_sha256"}[entry_name]), "current_metadata_tip", "%s does not equal immutable metadata at history tip." % current_name)
    return history, entries, cache, latest_base_path


def shape_lookup(semantics):
    slides = {s["slide_id"]: s for s in semantics["slides"]}
    shapes = {(s["slide_id"], sh["shape_id"]): sh for s in semantics["slides"] for sh in s["shapes"]}
    return slides, shapes


def audit_gold(out, pdf_path, current_sem, issues):
    gold = load(out / "page-gold.json")
    check(issues, gold.get("source_pdf_sha256") == sha(pdf_path), "gold_source_hash", "Evidence map source PDF hash differs from the actual source.")
    check(issues, gold.get("core_sha256") == object_hash(core_semantics(current_sem)), "gold_core", "page-gold.json does not describe actual current core semantics.")
    try:
        doc, texts = pdf_page_texts(pdf_path)
    except Exception as exc:
        issue(issues, "source_pdf_reopen", exc)
        return
    slides, shapes = shape_lookup(current_sem)
    page_ids = [p.get("slide_id") for p in gold.get("pages", [])]
    check(issues, page_ids == current_sem["slide_order"], "gold_page_order", "Evidence-gold slide order differs from the actual deck.")
    try:
        for page in gold.get("pages", []):
            slide_id = page["slide_id"]
            actual_page = slides.get(slide_id)
            if actual_page is None:
                issue(issues, "gold_unknown_slide", slide_id)
                continue
            for binding in page.get("shape_evidence", []):
                key = (slide_id, binding.get("shape_id"))
                shape = shapes.get(key)
                if shape is None:
                    issue(issues, "evidence_target_missing", "Evidence-bound shape missing: %s" % (key,))
                    continue
                check(issues, binding.get("text_sha256") == shape.get("text_sha256"), "evidence_text_binding", "Visible text changed without updating its evidence binding on %s." % (key,))
                try:
                    validate_evidence(binding.get("evidence", []), shape.get("text", ""), doc, texts, "slide_id %s shape_id %s" % key, require=binding.get("scientific", True))
                except Exception as exc:
                    issue(issues, "evidence_or_numeric_invalid", exc)
            for binding in page.get("figure_evidence", []):
                shape = shapes.get((slide_id, binding.get("shape_id")))
                if shape is None:
                    issue(issues, "figure_shape_missing", "Declared figure missing on slide_id %s." % slide_id)
                    continue
                if "display_bbox_emu" in binding:
                    check(issues, binding.get("display_bbox_emu") == shape.get("bbox_emu"), "figure_display_bbox",
                          "page-gold figure display bbox differs from the real shape on slide_id %s shape_id %s." % (slide_id, shape.get("shape_id")))
                evidence = binding.get("evidence", [])
                try:
                    validate_evidence(evidence, str(evidence[0].get("figure") or evidence[0].get("table") or ""), doc, texts, "figure slide_id %s" % slide_id, require=True)
                    ev = evidence[0]
                    with tempfile.TemporaryDirectory(prefix="figure-pixel-audit-") as temp:
                        expected_path = Path(temp) / "expected-300dpi.png"
                        rendered = doc[ev["page"] - 1].render_clip(ev["source_bbox"], 300, expected_path)
                        expected_hash = sha(expected_path)
                        check(issues, shape.get("image_sha256") == expected_hash, "figure_pixel_provenance", "Embedded figure pixels are not the exact declared 300-DPI PDF clip on slide_id %s." % slide_id)
                        check(issues, binding.get("clip_pixels_at_300dpi", rendered["clip_pixels"]) == rendered["clip_pixels"], "figure_clip_window", "Recorded output-pixel clip window differs from reproducible PDF-point crop.")
                        scale_pt = (shape["bbox_emu"][2] / 914400.0 * 72.0) / float(ev["source_bbox"][2] - ev["source_bbox"][0])
                        heights = [value for value in doc[ev["page"] - 1].word_heights(ev["source_bbox"]) if value > 0]
                        if heights:
                            effective = min(heights) * scale_pt
                            check(issues, effective >= max(8.5, float(binding.get("source_text_min_pt", 8.5))) - .05, "figure_text_miniaturized",
                                  "Source text/caption glyph box is effectively %.2f pt on slide_id %s; full caption presence does not prove readability." % (effective, slide_id))
                        asset = out / binding.get("path", "missing")
                        check(issues, asset.is_file() and sha(asset) == expected_hash and binding.get("sha256") == expected_hash, "figure_asset_hash", "External provenance asset is missing/altered on slide_id %s." % slide_id)
                except Exception as exc:
                    issue(issues, "figure_evidence_or_bbox", exc)
            notes_binding = page.get("notes_evidence")
            if notes_binding is not None:
                try:
                    validate_evidence(notes_binding.get("evidence", []), actual_page["notes"], doc, texts, "notes slide_id %s" % slide_id, require=notes_binding.get("scientific", False))
                    visible = "\n".join(sh.get("text", "") for sh in actual_page["shapes"])
                    validate_notes_separation(actual_page["notes"], visible)
                except Exception as exc:
                    issue(issues, "notes_evidence_or_copy", exc)
    finally:
        doc.close()


def audit_applied_ops(out, current_sem, revision, issues, package_parts=None):
    slides, shapes = shape_lookup(current_sem)
    gold = load(out / "page-gold.json")
    bound_keys = {(page.get("slide_id"), binding.get("shape_id")) for page in gold.get("pages", []) for binding in page.get("shape_evidence", [])}
    figure_bindings = {(page.get("slide_id"), binding.get("shape_id")): binding
                       for page in gold.get("pages", []) for binding in page.get("figure_evidence", [])}
    for applied in revision.get("changes", {}).get("applied_operations", []):
        kind = applied.get("op")
        slide_id = applied.get("slide_id")
        if kind in {"replace_text", "replace_bullets"}:
            shape = shapes.get((slide_id, applied.get("shape_id")))
            check(issues, shape is not None and shape.get("text") == applied.get("after_text"), "operation_text_not_applied", "Declared text operation did not land on its stable target: %s" % applied)
            check(issues, shape is not None and shape.get("text") != applied.get("before_text"), "operation_text_noop", "Declared replacement did not change target text: %s" % applied)
        elif kind == "bind_evidence":
            key = (slide_id, applied.get("shape_id"))
            check(issues, key in shapes and shapes[key].get("text") == applied.get("after_text") and key in bound_keys,
                  "operation_evidence_binding_missing", "Declared evidence-only binding is absent or its text changed: %s" % applied)
        elif kind == "set_notes":
            slide = slides.get(slide_id)
            check(issues, slide is not None and sha_bytes(slide["notes"].encode("utf-8")) == applied.get("after_notes_sha256"), "operation_notes_not_applied", "Declared notes operation is absent or changed: %s" % applied)
        elif kind == "set_shape_geometry":
            key = (slide_id, applied.get("shape_id"))
            shape = shapes.get(key)
            check(issues, shape is not None and shape.get("bbox_emu") == applied.get("after_rect_emu"),
                  "operation_geometry_not_applied", "Declared after rect did not land on the real stable target: %s" % applied)
            check(issues, shape is not None and applied.get("before_text") == applied.get("after_text") == shape.get("text", ""),
                  "operation_geometry_text_changed", "Geometry operation changed target text or misrecorded before/after text: %s" % applied)
            if shape is not None and shape.get("text_sha256") is not None:
                check(issues, applied.get("before_text_sha256") == applied.get("after_text_sha256") == shape.get("text_sha256"),
                      "operation_geometry_text_hash", "Geometry target text hash changed: %s" % applied)
            realization = applied.get("operation_realization", {})
            check(issues, realization.get("method") == "stdlib Shape.left/top/width/height" and
                  realization.get("realized_rect_emu") == applied.get("after_rect_emu"),
                  "operation_geometry_realization", "Geometry operation realization is missing or inconsistent: %s" % applied)
            if key in figure_bindings:
                check(issues, figure_bindings[key].get("display_bbox_emu") == applied.get("after_rect_emu"),
                      "operation_geometry_gold_bbox", "Evidence figure display bbox was not updated to the realized rect: %s" % applied)
        elif kind in {"insert_figure", "add_slide", "insert_picture"}:
            slide = slides.get(slide_id)
            check(issues, slide is not None, "operation_slide_missing", "Declared %s slide missing: %s" % (kind, applied))
            if kind == "insert_figure":
                check(issues, (slide_id, applied.get("shape_id")) in shapes, "operation_figure_missing", "Declared inserted figure missing: %s" % applied)
            elif kind == "add_slide":
                for chart in applied.get("inserted_charts", []) or []:
                    chart_key = (slide_id, chart.get("shape_id"))
                    check(issues, chart_key in shapes, "operation_chart_missing",
                          "Declared imported native chart shape is missing: %s" % chart)
                    target_part = chart.get("target_chart_part")
                    parts = package_parts or {}
                    check(issues, bool(target_part) and target_part in parts, "operation_chart_part_missing",
                          "Imported chart part is missing from the final package: %s" % chart)
                    for copied in chart.get("copied_parts", []) or []:
                        check(issues, copied in parts, "operation_chart_dependency_missing",
                              "Imported chart dependency part is missing: %s" % copied)
            elif kind == "insert_picture":
                shape = shapes.get((slide_id, applied.get("shape_id")))
                check(issues, shape is not None, "operation_picture_missing", "Declared inserted picture missing: %s" % applied)
                if shape is not None:
                    check(issues, shape.get("image_sha256") == applied.get("asset_sha256"), "operation_picture_hash",
                          "Inserted picture bytes differ from the declared inventoried asset: %s" % applied)
                    check(issues, shape.get("bbox_emu") == applied.get("display_bbox_emu"), "operation_picture_geometry",
                          "Inserted picture display bbox differs from the realized aspect-preserving place: %s" % applied)
        elif kind == "delete_slide":
            check(issues, slide_id not in slides, "operation_delete_not_applied", "Deleted slide still exists: %s" % applied)
        elif kind == "move_slide":
            slide = slides.get(slide_id)
            position = applied.get("to_index")
            for later in revision.get("changes", {}).get("applied_operations", []):
                if later.get("operation_index", -1) <= applied.get("operation_index", -1):
                    continue
                later_kind = later.get("op")
                if later_kind == "add_slide" and later.get("at_index", 10**9) <= position:
                    position += 1
                elif later_kind == "delete_slide" and later.get("deleted_index", 10**9) < position:
                    position -= 1
                elif later_kind == "move_slide":
                    old, new = later.get("from_index"), later.get("to_index")
                    if position == old:
                        position = new
                    else:
                        if old < position:
                            position -= 1
                        if position >= new:
                            position += 1
            check(issues, slide is not None and slide["slide_index"] == position,
                  "operation_move_not_applied", "Moved slide is absent or not at the position implied by ordered structural operations: %s" % applied)


def audit_editable_layout(current_sem, revision, issues):
    policy = revision.get("font_policy", {})
    # None is a real inheritance policy.  In particular, an explicit typeface
    # already present in the template is not drift merely because no replacement
    # family was requested.  Only a nonempty explicit requirement is compared;
    # run.font=None remains unresolved inheritance for format_audit to resolve.
    required_family = policy.get("font_family")
    required_family = str(required_family).strip() if required_family is not None else None
    minima = revision.get("font_minima", {"title_min_pt": 26, "body_min_pt": 18})
    for slide in current_sem["slides"]:
        for shape in slide["shapes"]:
            x, y, w, h = shape["bbox_emu"]
            ptype = str(shape.get("placeholder", {}).get("type", "")).upper()
            is_fixed_chrome = any(token in ptype for token in ("DATE", "FOOTER", "SLIDE_NUMBER"))
            has_visible_text = any(run["text"].strip() for paragraph in shape.get("paragraphs", []) for run in paragraph["runs"])
            if min(w, h) <= 0 and is_fixed_chrome and not has_visible_text:
                # Template-native disabled date/footer/slide-number placeholders can carry
                # zero-size inherited boxes. They are not edited content; skipping them is
                # not a waiver for title/body/picture geometry checks below.
                continue
            check(issues, min(w, h) > 0 and x >= 0 and y >= 0 and x + w <= current_sem["slide_width"] and y + h <= current_sem["slide_height"], "shape_bounds", "Shape outside/zero on slide %s: %s" % (slide["slide_index"], shape["name"]))
            for paragraph in shape.get("paragraphs", []):
                for run in paragraph["runs"]:
                    if not run["text"].strip() or run.get("size_pt") is None:
                        continue
                    ptype_value = shape.get("placeholder", {}).get("type", "")
                    is_title = "TITLE" in str(ptype_value).upper() and "SUBTITLE" not in str(ptype_value).upper()
                    minimum = minima["title_min_pt"] if is_title else minima["body_min_pt"]
                    check(issues, run["size_pt"] >= float(minimum) - .01, "font_size", "%.1f pt text below %.1f pt minimum on slide %s shape %s." % (run["size_pt"], minimum, slide["slide_index"], shape["name"]))
                    # Typefaces otherwise remain inherited from the actual
                    # master/layout/run.  Never invent a default Arial rule.
                    if required_family and run.get("font"):
                        check(issues, compact(run["font"]).casefold() == compact(required_family).casefold(),
                              "font_family_drift", "Explicit run font %r differs from required %r on slide %s shape %s." %
                              (run["font"], required_family, slide["slide_index"], shape["name"]))


def soffice_path(explicit=None):
    if explicit:
        path = Path(explicit)
        return str(path.resolve()) if path.is_file() else None
    for env in ("SOFFICE", "LIBREOFFICE_PROGRAM"):
        if os.environ.get(env) and Path(os.environ[env]).is_file():
            return str(Path(os.environ[env]).resolve())
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return str(Path(found).resolve())
    home = os.environ.get("LIBREOFFICE_HOME")
    if home:
        for name in ("program/soffice", "program/soffice.exe"):
            path = Path(home) / name
            if path.is_file():
                return str(path.resolve())
    candidates = []
    for env in ("ProgramFiles", "ProgramFiles(x86)"):
        if os.environ.get(env):
            candidates.append(Path(os.environ[env]) / "LibreOffice" / "program" / "soffice.exe")
    candidates += [Path("/usr/bin/soffice"), Path("/usr/local/bin/soffice"), Path("/opt/libreoffice/program/soffice"), Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")]
    for path in candidates:
        if path.is_file():
            return str(path.resolve())
    if os.name == "nt":
        try:
            import winreg
            for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
                for key in (r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe", r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe"):
                    try:
                        with winreg.OpenKey(root, key) as handle:
                            value = winreg.QueryValue(handle, None)
                            if value and Path(value).is_file():
                                return str(Path(value).resolve())
                    except OSError:
                        pass
        except ImportError:
            pass
    return None


def export_pdf(deck, render_dir, explicit, issues):
    exe = soffice_path(explicit)
    info = {"requested_mode": "fresh", "renderer": "LibreOffice headless + system Poppler", "soffice_detected": bool(exe), "soffice_path": exe,
            "deck_sha256": sha(deck), "pdf": "rendered/presentation.pdf", "png_pattern": "rendered/slide-NNN.png",
            "scientific_quality": "render success does not certify scientific quality"}
    if not exe:
        issue(issues, "renderer_missing", "LibreOffice was not detected; rendering not claimed.", "partial")
        return None, info
    profile = Path(tempfile.mkdtemp(prefix="ppt-lo-profile-"))
    render_dir.mkdir(parents=True, exist_ok=True)
    pdf = render_dir / "presentation.pdf"
    if pdf.exists():
        pdf.unlink()
    for stale in render_dir.glob("slide-*.png"):
        stale.unlink()
    version_exe = Path(exe).with_name("soffice.com") if os.name == "nt" else Path(exe)
    if not version_exe.is_file():
        version_exe = Path(exe)
    try:
        with tempfile.TemporaryFile() as log:
            proc = subprocess.run([str(version_exe), "--headless", "--version"], stdout=log, stderr=log, timeout=20)
            log.seek(0)
            info["soffice_version"] = log.read().decode("utf-8", "replace").strip().splitlines()[0:1]
            info["version_returncode"] = proc.returncode
    except Exception as exc:
        info["version_error"] = str(exc)
    command = [exe, "--headless", "--convert-to", "pdf:impress_pdf_Export", "--outdir", str(render_dir), "-env:UserInstallation=" + profile.as_uri(), str(deck)]
    info["command"] = command
    try:
        with (render_dir / "libreoffice.stdout.log").open("wb") as stdout, (render_dir / "libreoffice.stderr.log").open("wb") as stderr:
            proc = subprocess.run(command, stdout=stdout, stderr=stderr, timeout=180, cwd=str(render_dir))
        info["returncode"] = proc.returncode
    except Exception as exc:
        issue(issues, "renderer_process", exc, "partial")
        shutil.rmtree(profile, ignore_errors=True)
        return None, info
    shutil.rmtree(profile, ignore_errors=True)
    generated = render_dir / (deck.stem + ".pdf")
    if generated != pdf and generated.is_file():
        if pdf.exists():
            pdf.unlink()
        generated.replace(pdf)
    if proc.returncode != 0 or not pdf.is_file() or pdf.stat().st_size == 0:
        issue(issues, "render_pdf_missing", "LibreOffice did not produce a valid PDF; inspect actual logs.", "partial")
        return None, info
    return pdf, info


def raster_page(page, path):
    page.raster(path, scale=1.7)
    return read_png(path)


def audit_render(pdf, current_sem, render_dir, issues, regenerate=True, old_report=None):
    if old_report is not None:
        check(issues, old_report.get("deck_sha256") == sha(render_dir.parent / "presentation.pptx"), "render_deck_hash", "Existing render report belongs to a different deck.")
        check(issues, old_report.get("pdf_sha256") == sha(pdf), "render_pdf_tamper", "Existing rendered PDF bytes differ from render-result.json.")
    pages = []
    try:
        doc = PDFDocument(str(pdf))
    except Exception as exc:
        issue(issues, "rendered_pdf_open", exc)
        return {"status": "failed", "pages": []}
    check(issues, len(doc) == current_sem["slide_count"], "render_page_count", "Rendered PDF count %s differs from PPTX count %s." % (len(doc), current_sem["slide_count"]))
    for index in range(min(len(doc), current_sem["slide_count"])):
        page = doc[index]
        text = doc.page_texts[index]
        png = render_dir / ("slide-%03d.png" % (index + 1))
        regenerated_hash = None
        if regenerate:
            try:
                raster_page(page, png)
                regenerated_hash = sha(png)
            except Exception as exc:
                issue(issues, "png_render", "Page %d: %s" % (index + 1, exc), "partial")
        else:
            check(issues, png.is_file(), "render_png_missing", str(png))
            if png.is_file() and old_report is not None and index < len(old_report.get("pages", [])):
                check(issues, sha(png) == old_report["pages"][index].get("png_sha256"), "render_png_tamper", "Existing PNG hash mismatch on page %d." % (index + 1))
                expected_path = render_dir / ("audit-expected-%03d.png" % (index + 1))
                try:
                    raster_page(page, expected_path)
                    difference = pixel_difference(read_png(png), read_png(expected_path))
                    if not difference.get("identical"):
                        issue(issues, "render_png_pixel_tamper", "Existing PNG pixels differ from actual PDF raster on page %d: %s" % (index + 1, difference))
                except Exception as exc:
                    issue(issues, "render_png_audit", exc)
                finally:
                    expected_path.unlink(missing_ok=True)
        expected_shapes = []
        for shape in current_sem["slides"][index]["shapes"]:
            if not shape.get("text", "").strip():
                continue
            paragraphs = shape.get("paragraphs", [])
            if len(paragraphs) > 1:
                values = ["".join(run["text"] for run in paragraph["runs"]) for paragraph in paragraphs]
                values = [value for value in values if value.strip()]
            else:
                values = [shape["text"]]
            expected_shapes.extend({"text": value, "bbox_emu": shape.get("bbox_emu")} for value in values)
        missing = []
        for expected in expected_shapes:
            value = expected["text"]
            if compact(value) in compact(text):
                continue
            # Wrapped lines can be interleaved with a neighboring chart title in
            # whole-page extraction order. Verify the same full paragraph inside
            # the actual shape's PDF-point clip before declaring it missing.
            bbox = expected.get("bbox_emu") or [0, 0, 0, 0]
            if min(bbox[2:]) > 0:
                sx = float(page.rect.width) / float(current_sem["slide_width"])
                sy = float(page.rect.height) / float(current_sem["slide_height"])
                clip = (bbox[0] * sx - 2, bbox[1] * sy - 2,
                        (bbox[0] + bbox[2]) * sx + 2, (bbox[1] + bbox[3]) * sy + 2)
                try:
                    if compact(value) in compact(page.clipped_text(clip)):
                        continue
                except Exception:
                    pass
            missing.append(value)
        check(issues, not missing, "render_text_missing", "Rendered page %d lacks expected editable shape text: %s" % (index + 1, missing))
        check(issues, "�" not in text, "replacement_glyph", "Rendered page %d has Unicode replacement glyphs." % (index + 1))
        out_bounds = []
        try:
            for block in page.get_text("blocks"):
                x0, y0, x1, y1 = block["bbox"]
                if x0 < -1 or y0 < -1 or x1 > page.rect.width + 1 or y1 > page.rect.height + 1:
                    out_bounds.append([x0, y0, x1, y1])
        except Exception as exc:
            issue(issues, "render_text_bbox", "Page %d bbox extraction failed: %s" % (index + 1, exc))
        check(issues, not out_bounds, "render_text_bounds", "Rendered page %d text blocks outside page: %s" % (index + 1, out_bounds))
        png_metrics = None
        blank = not bool(text.strip())
        if png.is_file():
            try:
                png_metrics = image_metrics(read_png(png))
                blank = not text.strip() and png_metrics["blank_by_pixels"]
            except Exception as exc:
                issue(issues, "render_png_decode", "Page %d: %s" % (index + 1, exc))
        check(issues, not blank, "render_blank_page", "Rendered page %d is blank." % (index + 1))
        try:
            fonts = sorted(set(doc.fonts(index + 1, index + 1)))
        except Exception as exc:
            fonts = []
            issue(issues, "render_font_inventory", "Page %d: %s" % (index + 1, exc), "partial")
        pages.append({"slide": index + 1, "png": relative_or_string(png, render_dir.parent) if png.is_file() else None,
                      "png_sha256": sha(png) if png.is_file() else None, "regenerated_png_sha256": regenerated_hash,
                      "text_characters": len(text), "missing_editable_text": missing, "out_of_bounds_text_blocks": out_bounds,
                      "blank": blank, "png_metrics": png_metrics, "rendered_fonts": fonts})
    doc.close()
    return {"pages": pages}


def verify(spec_path, deck, out, soffice=None, render_mode="fresh"):
    spec = load(spec_path)
    issues = []
    current_deck = deck.resolve()
    check(issues, current_deck.is_file(), "deck_missing", str(current_deck))
    pdf_path = resolve(spec_path.parent, spec.get("source_pdf"))
    prs = None
    if current_deck.is_file():
        media, current_parts = open_zip(current_deck, issues)
        try:
            prs = open_presentation(current_deck)
            current_sem = deck_semantics(prs)
            check(issues, any(shape.get("text", "").strip() for slide in current_sem["slides"] for shape in slide["shapes"]), "editable_text_shapes", "No editable slide text found.")
        except Exception as exc:
            issue(issues, "pptx_reopen", exc)
            current_sem = {"slides": [], "slide_count": 0, "slide_order": [], "slide_width": 0, "slide_height": 0}
    else:
        current_sem = {"slides": [], "slide_count": 0, "slide_order": [], "slide_width": 0, "slide_height": 0}
    history, entries, cache, latest_base = audit_history(out, spec, current_deck, issues)
    revision = load(out / "revision.json") if (out / "revision.json").is_file() else {}
    if entries and current_sem["slides"]:
        current_sem_current = current_sem
        base_path = out / entries[-2]["snapshot"] if len(entries) > 1 else Path(revision.get("source", {}).get("base_deck", spec["base_deck"]))
        try:
            base_sem = cache.get(entries[-2]["id"]) if len(entries) > 1 else deck_semantics(open_presentation(base_path))
            revision_for_scope = dict(revision)
            revision_for_scope["_current_deck"] = str(current_deck)
            scope_check(base_path, base_sem, current_sem_current, revision_for_scope, issues)
        except Exception as exc:
            issue(issues, "current_base_reopen", exc)
        computed_diff = diff_semantics(base_sem, current_sem_current)
        current_diff = load(out / "slide-diff.json")
        for key in ("base_slide_count", "current_slide_count", "base_order", "current_order", "pages"):
            check(issues, current_diff.get(key) == computed_diff.get(key), "current_slide_diff", "Current per-page diff differs from base/current independent comparison at " + key)
        audit_applied_ops(out, current_sem_current, revision, issues, package_parts=set(prs.package.parts) if prs is not None else set())
        audit_editable_layout(current_sem_current, revision, issues)
    if current_deck.is_file():
        audit_gold(out, pdf_path, current_sem, issues)
    checked = datetime.now(timezone.utc).isoformat()
    render_dir = out / "rendered"
    render_dir.mkdir(parents=True, exist_ok=True)
    old_report = load(out / "render-result.json") if render_mode == "audit-existing" and (out / "render-result.json").is_file() else None
    if render_mode == "audit-existing":
        pdf = render_dir / "presentation.pdf"
        check(issues, pdf.is_file(), "existing_render_missing", str(pdf))
        render_info = {"requested_mode": "audit-existing", "renderer": "existing LibreOffice PDF + independent Poppler re-raster/pixel audit",
                       "deck_sha256": sha(current_deck) if current_deck.is_file() else None, "pdf": "rendered/presentation.pdf"}
        if old_report is None:
            issue(issues, "existing_render_report_missing", "render-result.json is required for audit-existing mode.")
    else:
        pdf, render_info = export_pdf(current_deck, render_dir, soffice, issues)
    render_info.update({"checked_utc": checked, "official": spec.get("official"), "dynamic_contract": "Actual PDF/PNG existence, hashes, page text, fonts, bounds and blanks are recorded per run; missing renderer/export is never success."})
    dump(out / "render-info.json", render_info)
    render_result = {"schema": "render-result/1", "deck_sha256": sha(current_deck) if current_deck.is_file() else None,
                     "checked_utc": checked, "mode": render_mode, "pdf": "rendered/presentation.pdf" if pdf and pdf.is_file() else None,
                     "pdf_sha256": sha(pdf) if pdf and pdf.is_file() else None, "pages": [],
                     "visual_review_required": "Agent must open actual representative PNGs; technical export is not scientific-quality certification."}
    if pdf and pdf.is_file():
        render_result.update(audit_render(pdf, current_sem, render_dir, issues, regenerate=render_mode == "fresh", old_report=old_report))
    pre_format_status = "failed" if any(x["severity"] == "failed" for x in issues) else ("partial" if issues else "passed")
    render_result["status"] = pre_format_status if render_mode == "audit-existing" else ("partial" if not pdf else ("failed" if any(x["code"].startswith("render") for x in issues if x["severity"] == "failed") else "passed"))
    # Format audit deliberately starts only after actual render-result evidence is
    # available.  It reads the current PDF/font inventory independently where
    # possible, then its failed checks become total-verification issues below.
    dump(out / "render-result.json", render_result)
    try:
        format_report = audit_format(spec_path, current_deck, out, out / "format-report.json", overwrite=True)
        issues.extend(format_report.get("issues", []))
    except Exception as exc:
        issue(issues, "format_audit", "Format audit did not complete: %s" % exc)
        format_report = {"schema": "format-audit/1", "status": "failed", "all_pass": False,
                         "checks": [{"id": "format_audit_completion", "required": True,
                                     "measured": {"error": str(exc)}, "pass": False}],
                         "issues": [{"code": "format_audit", "detail": str(exc), "severity": "failed"}]}
        dump(out / "format-report.json", format_report)
    status = "failed" if any(x["severity"] == "failed" for x in issues) else ("partial" if issues else "passed")
    if render_mode == "audit-existing":
        render_result["status"] = status
    dump(out / "render-result.json", render_result)
    dump(out / "render-report.json", render_result)
    verification = {"schema": "revision-verification/1", "status": status, "checked_utc": checked,
                    "deck": str(current_deck), "deck_sha256": sha(current_deck) if current_deck.is_file() else None,
                    "source_pdf": str(pdf_path), "current_revision": revision.get("id"), "issue_count": len(issues), "issues": issues,
                    "format_report": "format-report.json", "format_all_pass": format_report.get("all_pass") is True,
                    "checks_performed": ["ZIP CRC/package", "editable PPTX reopen/shapes/fonts/bounds", "exact source PDF quotes and numeric/unit locators",
                                         "figure label/caption/PDF-point bbox and pixel provenance", "notes separation and notes evidence",
                                         "explicit operation realization and out-of-scope slide/shape guards", "master/layout/theme/footer/slide-size preservation",
                                         "immutable snapshots, chain hashes, per-entry page diffs and restore semantics", "LibreOffice actual PDF export",
                                         "Poppler per-page PNG, page count/text/fonts/bounds/blank pages", "stdlib PNG CRC/decode + existing-render PDF/PNG pixel tamper audit",
                                         "format target signature + real slide-layout membership + fixed slide size/count",
                                         "adaptation source/target real hashes + target-base identity + complete source-page ledger and source-text identity (or not_requested/pass)",
                                         "same-layout title/body placeholder geometry and per-slide format summary",
                                         "explicit OOXML/system/rendered font requirements (null family = inheritance; otherwise inventory only)",
                                         "actual theme srgb/sysClr WCAG luminance/contrast only for explicit required pairs",
                                         "native PNG/srcRect/display aspect-ratio measurements for evidence-bound figures"],
                    "scientific_quality": "not assessed; exact text and successful rendering do not certify scientific quality or narrative effectiveness"}
    dump(out / "verification.json", verification)
    result = load(out / "result.json") if (out / "result.json").is_file() else {"case_id": str(spec.get("case_id", ""))}
    uncertainties = result.get("uncertainty", []) if isinstance(result.get("uncertainty", []), list) else []
    result.update({"case_id": str(spec.get("case_id", result.get("case_id", ""))), "status": status,
                   "pipeline_status": "independent revision and rendering verification " + status,
                   "verification": "verification.json", "render_report": "render-result.json", "render_info": "render-info.json",
                   "format_report": "format-report.json",
                   "rendered_pdf": render_result.get("pdf"), "uncertainty": uncertainties + [x["detail"] for x in issues],
                   "history": "history.json", "slide_diff": "slide-diff.json", "scientific_quality": verification["scientific_quality"]})
    dump(out / "result.json", result)
    print(json.dumps({"status": status, "issue_count": len(issues), "render_status": render_result["status"],
                      "issues": issues[:8], "verification": str(out / "verification.json")}, ensure_ascii=False))
    return verification


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--spec", required=True, type=Path)
    parser.add_argument("--deck", required=True, type=Path)
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--soffice")
    parser.add_argument("--render-mode", choices=("fresh", "audit-existing"), default="fresh", help="Normal fresh re-export or forensic audit of the previous PDF/PNGs.")
    args = parser.parse_args()
    try:
        result = verify(args.spec.resolve(), args.deck.resolve(), args.out.resolve(), args.soffice, args.render_mode)
        return 0 if result["status"] == "passed" else (2 if result["status"] == "partial" else 1)
    except Exception as exc:
        print("VERIFY FAILED TO COMPLETE: " + str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
