#!/usr/bin/env python3
"""Build an editable evidence-bound PPTX from a compact pages.json curation file.

The normal path is:  prepare_case.py -> edit /app/work/pages.json -> build_pages.py
It changes the target template's layout/master/theme and adds pages as real
editable OOXML slides, with optional byte-preserved starting-deck media.
"""
from __future__ import annotations

import argparse
import copy
import json
import shutil
import sys
import uuid
from datetime import datetime, timezone
from pathlib import Path

from case_contract import (
    contract_spec, discover_official, discover_roles, load_json, sha256, write_json,
)
from harbor_case import auto_review, finalize, init_result, materialize_reports
from inspect_materials import inspect
from ooxml_deck import open_presentation
from prepare_spec import prepare as prepare_spec
from revision_core import RevisionError, choose_layout, deck_semantics, shape_record
from revise_deck import revise
from verify_revision import verify as verify_revision


class BuildError(ValueError):
    pass


def resolve_path(value, base):
    if value is None:
        return None
    path = Path(str(value)).expanduser()
    return path if path.is_absolute() else (Path(base) / path).resolve()


def _inventory(work):
    inspection = Path(work) / "inspection"
    return {"materials.json": load_json(inspection / "materials.json"),
            "source-pages.json": load_json(inspection / "source-pages.json"),
            "deck-inventory.json": load_json(inspection / "deck-inventory.json")}


def _placeholder_types(slide):
    title = body = None
    for shape in slide.shapes:
        try:
            ptype = str(shape.placeholder_format.type).upper()
        except Exception:
            continue
        if title is None and "TITLE" in ptype and "SUBTITLE" not in ptype:
            title = shape
        if body is None and any(token in ptype for token in ("BODY", "OBJECT", "SUBTITLE", "TEXT")):
            body = shape
    return title, body


def normalise_evidence(items):
    result = []
    if not isinstance(items, list):
        return result
    for item in items:
        if not isinstance(item, dict):
            continue
        value = copy.deepcopy(item)
        if "quote" in value and "verbatim_quote" not in value:
            value["verbatim_quote"] = value.pop("quote")
        if "verbatim_quote" not in value and isinstance(value.get("text"), str):
            value["verbatim_quote"] = value.pop("text")
        if "kind" not in value:
            value["kind"] = "text" if "source_bbox" not in value else "figure"
        result.append(value)
    return result


def normalise_bullets(page):
    bullets = page.get("bullets")
    if isinstance(bullets, list):
        value = [str(item).strip() for item in bullets if str(item).strip()]
        if value:
            return value
    if isinstance(page.get("body"), list):
        return [str(item).strip() for item in page["body"] if str(item).strip()]
    if isinstance(page.get("body"), str) and page["body"].strip():
        lines = [line.strip(" -•\t") for line in page["body"].splitlines() if line.strip()]
        return lines or [page["body"].strip()]
    return []


def normalise_layout(page, base_prs):
    raw = page.get("layout") or page.get("layout_name")
    if isinstance(raw, dict):
        if "name" in raw or "index" in raw:
            return raw
    if isinstance(raw, str) and raw.strip():
        name = raw.strip()
        names = {layout.name for layout in base_prs.all_layouts()}
        if name in names:
            return {"name": name}
        if name.isdigit():
            return {"index": int(name)}
    if isinstance(raw, int):
        return {"index": raw}
    # Fall back to a real title+body layout; never invent layout names.
    best = None
    for index, layout in enumerate(base_prs.all_layouts()):
        ptypes = []
        for shape in layout.placeholders:
            ptypes.append(str(getattr(shape.placeholder_format, "type", "")).upper())
        has_title = any("TITLE" in t and "SUBTITLE" not in t for t in ptypes)
        has_body = any(any(x in t for x in ("BODY", "OBJECT", "SUBTITLE", "TEXT")) for t in ptypes)
        score = (2 if has_title else 0) + (3 if has_body else 0)
        if page.get("images"):
            body_area = 0
            for shape in layout.placeholders:
                if any(x in str(shape.placeholder_format.type).upper() for x in ("BODY", "OBJECT", "SUBTITLE", "TEXT")):
                    body_area = max(body_area, int(shape.width) * int(shape.height))
            score += body_area / 1e15
        if best is None or score > best[0]:
            best = (score, layout.name)
    if best is None:
        raise BuildError("Target template has no usable slide layout.")
    return {"name": best[1]}


def default_image_body_rect(prs, image_count, layout=None):
    width, height = prs.slide_width / 914400.0, prs.slide_height / 914400.0
    margin_x = max(0.45, width * 0.05)
    title_bottom = 0.0
    if layout is not None:
        for shape in layout.placeholders:
            ptype = str(getattr(shape.placeholder_format, "type", "")).upper()
            if "TITLE" in ptype and "SUBTITLE" not in ptype:
                title_bottom = max(title_bottom, (int(shape.top) + int(shape.height)) / 914400.0)
    top = max(height * 0.18, title_bottom + 0.14)
    bottom_margin = max(0.55, height * 0.085)
    usable_h = max(1.2, height - top - bottom_margin)
    gap = max(0.16, width * 0.014)
    body_w = max(2.6, width * 0.44)
    image_x = margin_x + body_w + gap
    image_w = max(1.5, width - margin_x - image_x)
    rects = []
    if image_count <= 1:
        rects = [[image_x, top, image_w, usable_h]]
    else:
        half = (usable_h - 0.14 * (image_count - 1)) / float(image_count)
        for index in range(image_count):
            rects.append([image_x, top + index * (half + 0.14), image_w, half])
    return [margin_x, top, body_w, usable_h], rects


def page_to_add_operation(page, index, base_prs, starting=None):
    evidence = normalise_evidence(page.get("evidence"))
    bullets = normalise_bullets(page)
    title = page.get("title")
    claim = page.get("claim")
    if not isinstance(title, str) or not title.strip():
        raise BuildError("Page %d is missing a nonempty title." % index)
    if not isinstance(claim, str) or not claim.strip():
        raise BuildError("Page %d is missing a nonempty claim." % index)
    notes = page.get("notes")
    if notes is None or (isinstance(notes, str) and not notes.strip()):
        notes = "Presenter guidance: explain the central claim and connect it to the cited source evidence."
    layout_spec = normalise_layout(page, base_prs)
    layout_obj = choose_layout(base_prs, layout_spec)
    operation = {"op": "add_slide", "at_index": index,
                 "layout": layout_spec,
                 "title": title.strip(), "claim": claim.strip(), "bullets": bullets,
                 "notes": notes,
                 "scientific": page.get("scientific", True),
                 "evidence": evidence}
    if page.get("notes_scientific") is not None:
        operation["notes_scientific"] = page["notes_scientific"]
    source_index = page.get("from_source_slide") or page.get("source_slide")
    if starting is not None and isinstance(source_index, int) and not page.get("merged_source_slides"):
        # Directly import the actual source slide tree. Only merged pages use the
        # explicitly disclosed text-reconstruction path.
        operation["source_deck"] = str(starting)
        operation["source_slide_index"] = source_index
        operation["content_mode"] = page.get("content_mode", "keep")
    if evidence:
        operation["notes_evidence"] = evidence
    images = page.get("images") or []
    charts = page.get("charts") or []
    if not isinstance(images, list):
        raise BuildError("Page %d images must be an array." % index)
    if not isinstance(charts, list):
        raise BuildError("Page %d charts must be an array." % index)
    if images or charts:
        asset_total = len(images) + len(charts)
        default_body, default_rects = default_image_body_rect(base_prs, asset_total, layout_obj)
        operation["body_rect_in"] = page.get("body_rect_in") or default_body
        normalised_images = []
        for image_index, image in enumerate(images):
            if not isinstance(image, dict):
                raise BuildError("Page %d images[%d] must be an object." % (index, image_index))
            if not image.get("image_path"):
                raise BuildError("Page %d images[%d] needs an explicit image_path." % (index, image_index))
            image_copy = copy.deepcopy(image)
            if not image_copy.get("rect_in"):
                image_copy["rect_in"] = default_rects[image_index] if image_index < len(default_rects) else default_rects[-1]
            normalised_images.append(image_copy)
        normalised_charts = []
        for chart_index, chart in enumerate(charts):
            if not isinstance(chart, dict):
                raise BuildError("Page %d charts[%d] must be an object." % (index, chart_index))
            for field in ("source_deck", "source_slide_index", "source_shape_id"):
                if not chart.get(field):
                    raise BuildError("Page %d charts[%d] needs %s." % (index, chart_index, field))
            chart_copy = copy.deepcopy(chart)
            if not chart_copy.get("rect_in"):
                position = len(images) + chart_index
                chart_copy["rect_in"] = default_rects[position] if position < len(default_rects) else default_rects[-1]
            normalised_charts.append(chart_copy)
        if normalised_images:
            operation["images"] = normalised_images
        if normalised_charts:
            operation["charts"] = normalised_charts
    else:
        if page.get("body_rect_in"):
            operation["body_rect_in"] = page["body_rect_in"]
        if page.get("title_rect_in"):
            operation["title_rect_in"] = page["title_rect_in"]
    return operation


def page_to_edit_operations(page, index, slide):
    evidence = normalise_evidence(page.get("evidence"))
    bullets = normalise_bullets(page)
    title_shape, body_shape = _placeholder_types(slide)
    if title_shape is None or body_shape is None:
        raise BuildError("Base slide %d lacks a real title or body placeholder; in-place page edits cannot add replacement placeholders. "
                         "Use a zero-slide target template or rebuild a clean base." % index)
    notes = page.get("notes") or "Presenter guidance: explain the central claim and connect it to the cited source evidence."
    operations = [{"op": "set_notes", "slide_index": index, "notes": notes,
                   "scientific": page.get("scientific", True), "evidence": evidence}]
    if evidence:
        operations[-1]["notes_evidence"] = evidence
    title = page.get("title")
    claim = page.get("claim", "")
    if not isinstance(title, str) or not title.strip():
        raise BuildError("Page %d is missing a nonempty title." % index)
    if not isinstance(claim, str) or not claim.strip():
        raise BuildError("Page %d is missing a nonempty claim." % index)
    operations.append({"op": "replace_text", "slide_index": index,
                       "target": {"shape_id": int(title_shape.shape_id)},
                       "text": title.strip(), "claim": claim.strip(),
                       "scientific": page.get("scientific", True), "evidence": evidence})
    operations.append({"op": "replace_bullets", "slide_index": index,
                       "target": {"shape_id": int(body_shape.shape_id)},
                       "bullets": bullets, "claim": claim.strip(),
                       "scientific": page.get("scientific", True), "evidence": evidence})
    return operations


def make_adaptation(pages, starting_path, target_path, target_count, starting_count):
    if isinstance(pages.get("adaptation"), dict):
        adaptation = copy.deepcopy(pages["adaptation"])
        for field in ("source_starting_deck", "target_template"):
            if field in adaptation and isinstance(adaptation[field], dict):
                # Formal style is resolved by prepare_spec only via a raw path or role selector.
                value = adaptation[field]
                if isinstance(value, dict) and set(value) == {"role"}:
                    pass
                elif isinstance(value, dict) and "path" in value:
                    adaptation[field] = value["path"]
        adaptation["source_starting_deck"] = adaptation.get("source_starting_deck") or str(starting_path)
        adaptation["target_template"] = adaptation.get("target_template") or str(target_path)
        adaptation.setdefault("page_map", [])
        adaptation.setdefault("excluded_source_slides", [])
        return adaptation
    mapped, used, excluded = [], set(), []
    merged_reasons = {}
    for target_index, page in enumerate(pages.get("pages", []), 1):
        for merged in page.get("merged_source_slides", []) or []:
            if isinstance(merged, int):
                merged_reasons.setdefault(merged, "Merged into target page %d with its scientific content carried in visible text/notes." % target_index)
        source_index = page.get("from_source_slide") or page.get("source_slide")
        if isinstance(source_index, int) and 1 <= source_index <= starting_count and source_index not in used:
            used.add(source_index)
            mapped.append({"source_slide_index": source_index, "target_slide_index": target_index,
                           "reason": page.get("adaptation_reason") or
                           "Target page %d was authored from the evidence and structure of starting slide %d." % (target_index, source_index)})
    for source_index in range(1, starting_count + 1):
        if source_index not in used:
            excluded.append({"slide_index": source_index,
                             "reason": merged_reasons.get(source_index) or
                             "Starting slide %d is not retained as a mapped target page; confirm this explicit exclusion is intentional." % source_index})
    return {"source_starting_deck": str(starting_path), "target_template": str(target_path),
            "page_map": mapped, "excluded_source_slides": excluded}


def resolve_roles(pages, case, task_text, inventory_dir, work):
    inv = {
        "materials.json": load_json(Path(inventory_dir) / "materials.json"),
        "source-pages.json": load_json(Path(inventory_dir) / "source-pages.json"),
        "deck-inventory.json": load_json(Path(inventory_dir) / "deck-inventory.json"),
    }
    roles = discover_roles(case, inv, task_text)
    base = Path(pages.get("__file__", work)).parent
    source_pdf = resolve_path(pages.get("source_pdf"), base) if pages.get("source_pdf") else None
    if source_pdf is None and roles.get("source_pdf"):
        source_pdf = Path(roles["source_pdf"]["path"])
    if source_pdf is None or not source_pdf.is_file():
        pdfs = inv["source-pages.json"].get("pdfs", [])
        if pdfs:
            source_pdf = Path(pdfs[0]["path"])
    if source_pdf is None or not source_pdf.is_file():
        raise BuildError("No actual source PDF could be resolved.")
    target = resolve_path(pages.get("target_template"), base) if pages.get("target_template") else None
    if target is None and roles.get("target_template") and roles["target_template"].get("path"):
        target = Path(roles["target_template"]["path"])
    starting = resolve_path(pages.get("starting_deck"), base) if pages.get("starting_deck") else None
    if starting is None and roles.get("starting_deck") and roles["starting_deck"].get("path"):
        starting = Path(roles["starting_deck"]["path"])
    if target is None and starting is not None:
        target, starting = starting, None
    if target is None or not target.is_file():
        raise BuildError("No actual target template/starting deck could be resolved.")
    if starting is not None and starting.resolve() == target.resolve():
        starting = None
    return source_pdf, target, starting, roles


def build(pages_path, work, out, case_path=None, task_path=None, replace=False, quiet=False):
    pages_path, work, out = Path(pages_path).resolve(), Path(work).resolve(), Path(out).resolve()
    case_path = Path(case_path).resolve() if case_path else Path("/input/case.json").resolve()
    task_path = Path(task_path).resolve() if task_path else Path("/input/task.md").resolve()
    if not case_path.is_file() or not task_path.is_file():
        raise BuildError("Actual case.json and task.md are required.")
    if not pages_path.is_file():
        raise BuildError("pages.json is missing: " + str(pages_path))
    pages = load_json(pages_path)
    if not isinstance(pages, dict) or not isinstance(pages.get("pages"), list):
        raise BuildError("pages.json must be an object with a pages array.")
    pages["__file__"] = str(pages_path)
    case = load_json(case_path)
    task_text = task_path.read_text(encoding="utf-8-sig")
    work.mkdir(parents=True, exist_ok=True)
    inspection = work / "inspection"
    if not (inspection / "materials.json").is_file():
        inspect(case_path, task_path, None, inspection)
    source_pdf, target, starting, roles = resolve_roles(pages, case, task_text, inspection, work)
    # Backup/replace an earlier output lineage so rebuilding is transactional.
    backup = None
    if (out / "history.json").is_file():
        if not replace:
            raise BuildError("Output already contains a revision lineage. Re-run with --replace to preserve it under work/iterations and rebuild from pages.json.")
        timestamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
        backup = work / "iterations" / ("output-%s-%s" % (timestamp, uuid.uuid4().hex[:8]))
        backup.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(out), str(backup))
        out.mkdir(parents=True, exist_ok=True)
    else:
        out.mkdir(parents=True, exist_ok=True)
    try:
        init_result(case_path, task_path, out)
        official, official_sources, official_uncertainties = discover_official(case, task_text)
        supplied_official = pages.get("official") if isinstance(pages.get("official"), dict) else {}
        official.update({key: copy.deepcopy(value) for key, value in supplied_official.items() if value is not None})
        if pages.get("official_sources") and isinstance(pages["official_sources"], dict):
            official_sources.update(pages["official_sources"])
        if official.get("target_slide_count") is None:
            official["target_slide_count"] = len(pages["pages"])
            official_sources["target_slide_count"] = "set from pages length at build time; requires review"
            official_uncertainties.append({"category": "cannot_judge", "field": "official.target_slide_count",
                                           "note": "Target slide count inferred from pages length; review actual task."})
        # Contract constraints may arrive under case.constraints or output constraints.
        target_count = int(official["target_slide_count"])
        if len(pages["pages"]) != target_count:
            raise BuildError("pages.json has %d pages but official.target_slide_count is %d; add/remove pages explicitly (no silent padding/truncation)."
                             % (len(pages["pages"]), target_count))
        base_prs = open_presentation(target)
        base_count = len(base_prs.slides)
        starting_count = len(open_presentation(starting).slides) if starting is not None else 0
        adaptation = None
        if starting is not None and starting.resolve() != target.resolve():
            adaptation = make_adaptation(pages, starting, target, target_count, starting_count)
        has_assets = any(page.get("images") or page.get("charts") for page in pages["pages"])
        distinct_target_template = starting is not None and starting.resolve() != target.resolve()
        delete_first = base_count > 0 and (distinct_target_template or base_count != target_count or has_assets)
        if base_count == 0 or delete_first:
            operations = [page_to_add_operation(page, index, base_prs, starting=starting)
                          for index, page in enumerate(pages["pages"], 1)]
            direct_count = sum(1 for operation in operations if operation.get("source_slide_index") is not None)
            if direct_count == len(operations):
                mode = "direct_import_starting_slides_into_target_template"
            elif direct_count:
                mode = "mixed_direct_import_and_source_bound_reconstruction"
            else:
                mode = "clear_template_sample_slides_then_add_pages" if delete_first else "add_pages_to_target_template"
        else:
            operations = []
            for index, (page, slide) in enumerate(zip(pages["pages"], base_prs.slides), 1):
                operations.extend(page_to_edit_operations(page, index, slide))
            mode = "edit_existing_base_slides"
        if not operations:
            raise BuildError("No operations were generated from pages.json.")
        font_policy = pages.get("font_policy") or {"font_family": None, "cjk_font_family": None,
                                                   "title_pt": 30, "body_pt": 20, "caption_pt": 18}
        format_policy = pages.get("format_policy") or {"uniform_title_geometry": True,
                                                       "required_font_families": [],
                                                       "required_contrast_pairs": [],
                                                       "max_image_aspect_ratio_error": 0.002}
        run_id = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ") + "-" + uuid.uuid4().hex[:8]
        run_dir = work / "runs" / run_id
        run_dir.mkdir(parents=True, exist_ok=False)
        uncertainty_items = []
        for item in list(official_uncertainties) + (pages.get("uncertainty") if isinstance(pages.get("uncertainty"), list) else []):
            if item not in uncertainty_items:
                uncertainty_items.append(item)
        deleted_template_slides = 0
        if delete_first:
            # Target templates often contain example slides.  Structural rules require
            # one delete_slide per revision; afterwards the fixed-count add batch starts
            # from an empty slide list while masters/layouts/theme remain untouched.
            base_for_delete = target
            for step in range(base_count):
                current_count = len(open_presentation(out / "presentation.pptx").slides) if step else base_count
                plan_delete = {
                    "case_id": str(case.get("case_id", case.get("id", ""))),
                    "source_pdf": str(source_pdf), "base_deck": str(base_for_delete),
                    "official": official, "font_policy": font_policy, "format_policy": format_policy,
                    "allowed_regions": [],
                    "operations": [{"op": "delete_slide", "slide_index": current_count,
                                    "reason": "Clear target-template sample slide before applying this template's real masters/layouts to the fixed-count adapted deck."}],
                    "reason": "Remove target-template sample slide %d of %d; template parts remain the package base." % (step + 1, base_count),
                    "uncertainty": copy.deepcopy(uncertainty_items),
                    "intermediate_template_clearing": True,
                    "pages_source": {"path": str(pages_path), "sha256": sha256(pages_path), "draft": bool(pages.get("draft"))},
                }
                if step == 0 and adaptation is not None:
                    plan_delete["adaptation"] = adaptation
                delete_plan_path = run_dir / ("plan-delete-%02d.json" % (step + 1))
                delete_spec_path = run_dir / ("spec-delete-%02d.json" % (step + 1))
                write_json(delete_plan_path, plan_delete)
                prepare_spec(delete_plan_path, inspection, out, delete_spec_path)
                revise(delete_spec_path, out)
                base_for_delete = out / "presentation.pptx"
                deleted_template_slides += 1
        plan = {"case_id": str(case.get("case_id", case.get("id", ""))),
                "source_pdf": str(source_pdf),
                "base_deck": str(out / "presentation.pptx") if delete_first else str(target),
                "official": official, "font_policy": font_policy, "format_policy": format_policy,
                "allowed_regions": [], "operations": operations,
                "reason": pages.get("reason") or "Build from curated pages.json against the real target template.",
                "uncertainty": copy.deepcopy(uncertainty_items),
                "pages_source": {"path": str(pages_path), "sha256": sha256(pages_path), "draft": bool(pages.get("draft"))}}
        if adaptation is not None and not delete_first:
            plan["adaptation"] = adaptation
        plan_path = run_dir / "plan.json"
        spec_path = run_dir / "spec.json"
        write_json(plan_path, plan)
        prepared, mapping, mapping_path = prepare_spec(plan_path, inspection, out, spec_path)
        revision = revise(spec_path, out)
        verification = verify_revision(spec_path, out / "presentation.pptx", out)
        # Curation gate: auto-drafted pages stay incomplete until the Agent has
        # actually curated narrative/evidence (draft=false, every needs_source_review cleared).
        unresolved_pages = []
        for index, page in enumerate(pages["pages"], 1):
            if page.get("needs_source_review"):
                unresolved_pages.append({"index": index, "id": page.get("id"), "title": page.get("title"),
                                         "reason": page.get("source_review_note") or
                                                   "Auto-drafted page: verify claim/bullets/numbers against the actual source, then clear needs_source_review."})
        curation = {"schema": "curation-report/1", "case_id": str(case.get("case_id", case.get("id", ""))),
                    "draft": bool(pages.get("draft", True)),
                    "unresolved_pages": unresolved_pages,
                    "all_pages_curated": (not pages.get("draft", True)) and not unresolved_pages,
                    "content_modes": [{"index": index, "id": page.get("id"),
                                       "content_mode": page.get("content_mode"),
                                       "from_source_slide": page.get("from_source_slide"),
                                       "merged_source_slides": page.get("merged_source_slides") or []}
                                      for index, page in enumerate(pages["pages"], 1)],
                    "pages_source": {"path": str(pages_path), "sha256": sha256(pages_path)},
                    "note": "Technical verification never certifies narrative curation; complete requires draft=false and zero unresolved pages."}
        write_json(out / "curation-report.json", curation)
        # Materialise reports and a factual automated render review; then bind contract.
        materialize_reports(case_path, task_path, out, make_visual=True)
        finalize(case_path, task_path, out, strict=False)
        result = load_json(out / "result.json")
        report = {"schema": "pages-build-report/1", "case_id": result.get("case_id"),
                  "mode": mode, "base_slide_count": base_count, "target_slide_count": target_count,
                  "template_sample_slides_removed": deleted_template_slides,
                  "page_count": len(pages["pages"]), "adaptation_present": adaptation is not None,
                  "run_dir": str(run_dir), "pages": str(pages_path),
                  "revision": (revision or {}).get("id") if isinstance(revision, dict) else None,
                  "status": result.get("status"), "case_status": result.get("case_status"),
                  "verification_status": result.get("verification_status"),
                  "visual_review_status": result.get("visual_review_status"),
                   "curation_status": result.get("curation_status"),
                   "pipeline_status": result.get("pipeline_status"),
                  "contract_complete": result.get("contract_complete"),
                  "unresolved_contract_fields": result.get("unresolved_contract_fields"),
                  "official_sources": official_sources,
                  "presentation": "presentation.pptx", "rendered_pdf": "rendered/presentation.pdf",
                  "page_count_deck": len(deck_semantics(open_presentation(out / "presentation.pptx")).get("slides", []))}
        write_json(work / "build-report.json", report)
        if not quiet:
            print(json.dumps(report, ensure_ascii=False))
        return report
    except Exception:
        # Restore prior output if a rebuild failed after moving it aside.
        if backup is not None and backup.is_dir():
            failed = work / "iterations" / ("failed-build-%s" % uuid.uuid4().hex[:8])
            if out.exists():
                shutil.move(str(out), str(failed))
            shutil.move(str(backup), str(out))
        raise


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--pages", default="/app/work/pages.json", type=Path)
    parser.add_argument("--work", default="/app/work", type=Path)
    parser.add_argument("--out", default="/app/output", type=Path)
    parser.add_argument("--case", default="/input/case.json", type=Path)
    parser.add_argument("--task", default="/input/task.md", type=Path)
    parser.add_argument("--replace", action="store_true",
                        help="Preserve an existing revision lineage under work/iterations and rebuild from pages.json.")
    args = parser.parse_args()
    try:
        report = build(args.pages, args.work, args.out, case_path=args.case, task_path=args.task, replace=args.replace)
        return 0
    except (BuildError, RevisionError, OSError, ValueError, json.JSONDecodeError) as exc:
        print("BUILD REJECTED: " + str(exc), file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
