#!/usr/bin/env python3
"""Transactional evidence-bound generation/local editing with immutable revisions."""
from __future__ import annotations

import argparse
import copy
import json
import math
import os
import re
import shutil
import stat
import sys
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path

from adaptation_core import (
    require_initial_base_is_target, validate_formal_adaptation,
)
from format_audit import picture_measurement
from ooxml_deck import Shape as OOXMLShape, ShapeCollection, set_text_frame as set_ooxml_text_frame
from pdf_tools import valid_bbox
from source_import import import_source_slide
from revision_core import (
    GEOMETRY_COLLISION_EPSILON_EMU, NON_TEXT, RevisionError, all_layouts, assert_text_fits,
    canonical, check_shape_precondition, check_slide_precondition, choose_layout, compact,
    core_semantics, deck_semantics, diff_semantics, dump, fixed_template_shape,
    geometry_invariant_xml_sha256, geometry_rect_emu, load, norm, notes_text, numeric_tokens,
    object_hash, open_presentation, pdf_page_texts, rect_inches, resolve, resolve_shape,
    resolve_slide, sha, sha_bytes, shape_record, slide_precondition_hash, structured_notes,
    validate_evidence, validate_notes_separation,
)

ID_RE = re.compile(r"^v(\d{3,})$")
PKG_PREFIXES = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/notesMasters/")


def Inches(value):
    """Convert spec inches to integer EMU without a third-party unit type."""
    return int(round(float(value) * 914400))


def readonly(path):
    try:
        Path(path).chmod(stat.S_IREAD | stat.S_IRGRP | stat.S_IROTH)
    except OSError:
        pass


def atomic_copy(source, target):
    target = Path(target)
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=target.name + ".", dir=str(target.parent))
    os.close(fd)
    try:
        shutil.copyfile(source, tmp)
        os.replace(tmp, target)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def atomic_json(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=path.name + ".", dir=str(target_dir(path)))
    os.close(fd)
    try:
        Path(tmp).write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def target_dir(path):
    return Path(path).parent


def history_entry_hash(entry, previous_hash):
    payload = {k: v for k, v in entry.items() if k != "chain_hash"}
    return sha_bytes(canonical({"previous": previous_hash, "entry": payload}).encode("utf-8"))


def validate_history(out):
    """Fail closed on altered histories/snapshots before any new output is committed."""
    path = out / "history.json"
    if not path.is_file():
        if (out / "presentation.pptx").exists():
            raise RevisionError("A current presentation exists without history.json; refusing to overwrite untracked work.")
        return {"schema": "academic-ppt-history/1", "entries": [], "head_chain_hash": None}, []
    history = load(path)
    entries = history.get("entries")
    if not isinstance(entries, list):
        raise RevisionError("history.json entries are missing or invalid.")
    previous_hash = None
    for index, entry in enumerate(entries, 1):
        if entry.get("id") != "v%03d" % index:
            raise RevisionError("Version IDs are noncontiguous or reordered in history.json.")
        expected_parent = entries[index - 2]["id"] if index > 1 else None
        if entry.get("parent") != expected_parent:
            raise RevisionError("Version parent does not equal the prior delivered revision; history tamper or unsupported branch.");
        if entry.get("chain_hash") != history_entry_hash(entry, previous_hash):
            raise RevisionError("Version chain hash mismatch; history has been modified.")
        version = out / entry["snapshot"]
        if not version.is_file() or sha(version) != entry.get("snapshot_sha256"):
            raise RevisionError("Immutable snapshot missing or altered: " + entry.get("snapshot", "unknown"))
        for field, key in (("revision_sha256", "revision"), ("revision_spec_sha256", "spec"),
                           ("slide_diff_sha256", "diff"), ("page_gold_sha256", "gold")):
            item = out / entry[key]
            if not item.is_file() or sha(item) != entry.get(field):
                raise RevisionError("Version metadata missing or altered: " + entry[key])
        previous_hash = entry["chain_hash"]
    if history.get("head_chain_hash") != previous_hash:
        raise RevisionError("history head_chain_hash is invalid.")
    if entries:
        current = out / "presentation.pptx"
        if not current.is_file() or sha(current) != entries[-1]["snapshot_sha256"]:
            raise RevisionError("Current deck does not equal the history tip; refusing to layer edits on an altered deck.")
    return history, entries


def inherit_constraints(spec, entries, out):
    current = load(out / "revision.json") if entries else {}
    official = copy.deepcopy(current.get("official", {}))
    incoming = spec.get("official")
    if not entries:
        if not isinstance(incoming, dict):
            raise RevisionError("First revision requires official audience, language, time_minutes and target_slide_count copied from the actual task.")
        official = copy.deepcopy(incoming)
    elif incoming is not None:
        if not isinstance(incoming, dict):
            raise RevisionError("official must be an object.")
        for key, value in incoming.items():
            if key in official and official[key] != value:
                raise RevisionError("Official constraint %s cannot be changed by a later revision without a new task." % key)
            official.setdefault(key, value)
    for key in ("audience", "language", "time_minutes", "target_slide_count"):
        if key not in official or official[key] in (None, "") or (key == "target_slide_count" and (not isinstance(official[key], int) or official[key] < 1)):
            raise RevisionError("Missing/invalid official." + key + "; use the organizer-frozen value, not a guessed default.")
    policy = copy.deepcopy(current.get("font_policy", {"font_family": None, "title_pt": 30, "body_pt": 20, "caption_pt": 18}))
    if "font_policy" in spec:
        if not isinstance(spec["font_policy"], dict):
            raise RevisionError("font_policy must be an object.")
        policy.update(spec["font_policy"])
    minima = copy.deepcopy(current.get("font_minima", {"title_min_pt": 26, "body_min_pt": 18}))
    if "font_minima" in spec:
        minima.update(spec["font_minima"])
    format_policy = copy.deepcopy(current.get("format_policy", {}))
    if "format_policy" in spec:
        if not isinstance(spec["format_policy"], dict):
            raise RevisionError("format_policy must be an object; omitted policies remain observation-only.")
        format_policy.update(spec["format_policy"])
    for key in ("font_family", "cjk_font_family"):
        if policy.get(key) is not None and (not isinstance(policy[key], str) or not policy[key].strip()):
            raise RevisionError(key + " must be null (inherit/preserve) or a nonempty explicit font family.")
    for key, default in (("title_pt", 30), ("body_pt", 20), ("caption_pt", 18)):
        policy[key] = float(policy.get(key, default))
    if policy["title_pt"] < float(minima["title_min_pt"]) or min(policy["body_pt"], policy["caption_pt"]) < float(minima["body_min_pt"]):
        raise RevisionError("Requested fonts violate official/default minima; auto-shrink is forbidden.")
    return official, policy, minima, format_policy


def inherit_adaptation(spec, entries, out, spec_path, base_path, base_hash, official):
    """Recompute and preserve adaptation; omission never drops lineage state."""
    supplied = "adaptation" in spec
    if entries:
        # Inheritance comes from the immutable, hash-validated history tip, not
        # from a mutable current JSON self-description.  Unadapted lineages keep
        # their previous behavior and do not gain a new current-file requirement.
        current = load(out / entries[-1]["revision"])
        if not supplied and "adaptation" not in current:
            return None
        current_public = out / "revision.json"
        if not current_public.is_file() or sha(current_public) != entries[-1]["revision_sha256"]:
            raise RevisionError("Current revision.json does not equal the validated history tip; adaptation inheritance is refused.")
    else:
        current = {}
    previous = current.get("adaptation")
    if not supplied and previous is None:
        return None
    if supplied and entries and previous is None:
        raise RevisionError("adaptation cannot be introduced after the first revision of an existing lineage.")
    value = spec["adaptation"] if supplied else previous
    adaptation = validate_formal_adaptation(value, spec_path.parent, official["target_slide_count"])
    if entries:
        if previous is None or adaptation != previous:
            raise RevisionError("adaptation must remain identical to the current validated revision; a later plan cannot switch source, target, page map, exclusions, hashes or coverage.")
        return copy.deepcopy(previous)
    require_initial_base_is_target(adaptation, base_path, base_hash)
    return adaptation


def base_gold(prs, source_pdf, source_hash):
    semantics = deck_semantics(prs)
    return {"schema": "page-gold/1", "source_pdf": str(source_pdf), "source_pdf_sha256": source_hash,
            "scientific_quality": "not assessed; evidence mappings require agent/source review",
            "pages": [{"slide_id": s["slide_id"], "slide_index": s["slide_index"], "layout": s["layout_name"],
                       "title": next((sh.get("text", "") for sh in s["shapes"]
                                       if "TITLE" in str(sh.get("placeholder", {}).get("type", "")).upper()
                                       and "SUBTITLE" not in str(sh.get("placeholder", {}).get("type", "")).upper()), ""),
                       "shape_evidence": [], "figure_evidence": [], "notes_evidence": None} for s in semantics["slides"]]}


def gold_page(gold, slide_id):
    for page in gold["pages"]:
        if page["slide_id"] == int(slide_id):
            return page
    raise RevisionError("Internal page-gold tracking lost slide %s." % slide_id)


def bind_shape(page, shape, binding, claim=None):
    page["shape_evidence"] = [x for x in page["shape_evidence"] if int(x["shape_id"]) != int(shape.shape_id)]
    record = {"shape_id": int(shape.shape_id), "shape_name": shape.name,
              "text_sha256": sha_bytes(shape.text.encode("utf-8")) if getattr(shape, "has_text_frame", False) else None,
              **binding}
    page["shape_evidence"].append(record)
    if claim is not None:
        page["claim"] = claim
    if shape.is_placeholder and "TITLE" in str(shape.placeholder_format.type).upper() and "SUBTITLE" not in str(shape.placeholder_format.type).upper():
        page["title"] = shape.text


def find_placeholder(slide, kind):
    candidates = []
    for shape in slide.placeholders:
        ptype = str(shape.placeholder_format.type).upper()
        if kind == "title" and "TITLE" in ptype and "SUBTITLE" not in ptype:
            candidates.append(shape)
            continue
        if kind == "body" and ("BODY" in ptype or "OBJECT" in ptype or "SUBTITLE" in ptype or "TEXT" in ptype):
            candidates.append(shape)
    return candidates[0] if candidates else None


def find_imported_text_shape(slide, kind, exclude=None):
    """Locate editable text on an imported slide even when the source used text boxes."""
    placeholder = find_placeholder(slide, kind)
    if placeholder is not None:
        return placeholder
    candidates = [shape for shape in slide.shapes
                  if getattr(shape, "has_text_frame", False) and shape.text.strip()
                  and (exclude is None or int(shape.shape_id) != int(exclude.shape_id))]
    if not candidates:
        return None
    if kind == "title":
        return sorted(candidates, key=lambda shape: (int(shape.top), -int(shape.width), int(shape.shape_id)))[0]
    return sorted(candidates, key=lambda shape: (-len(shape.text), -(int(shape.width) * int(shape.height)), int(shape.shape_id)))[0]


def make_fallback_textbox(slide, prs, role):
    """Editable fallback only when the real selected layout lacks that placeholder."""
    left_margin = Inches(0.7)
    usable_width = max(Inches(1.0), int(prs.slide_width) - 2 * left_margin)
    if role == "title":
        left, top = left_margin, Inches(0.45)
        height = min(Inches(0.95), max(Inches(0.5), int(prs.slide_height) * 0.18))
        name = "Fallback editable title"
    else:
        left = left_margin
        top = min(Inches(1.55), max(Inches(1.1), int(prs.slide_height) * 0.22))
        height = max(Inches(1.0), int(prs.slide_height) - top - Inches(0.65))
        name = "Fallback editable body"
    return slide.shapes.add_textbox(left, top, usable_width, height, name=name)


def font_size_for(shape, policy, role):
    sizes = [run.font.size.pt for p in shape.text_frame.paragraphs for run in p.runs if run.font.size is not None]
    if role == "title":
        return max(float(policy["title_pt"]), max(sizes or [0]))
    return max(float(policy["body_pt"]), max(sizes or [0]))


def set_shape_text(shape, text, bullets, policy, role):
    if not getattr(shape, "has_text_frame", False):
        raise RevisionError("Target shape is not editable text.")
    if bullets is None:
        values = [text]
    else:
        if not isinstance(bullets, list) or not bullets or len(bullets) > 8 or any(not isinstance(x, str) or not x.strip() for x in bullets):
            raise RevisionError("bullets must contain 1–8 nonempty strings; content cannot be silently truncated.")
        values = bullets
    size = font_size_for(shape, policy, role)
    assert_text_fits(shape, values, size, role)
    if isinstance(shape, OOXMLShape):
        # Preserve this target's actual paragraph/run properties, typeface,
        # theme/scheme color, margins and geometry.  Only text plus necessary
        # run/paragraph nodes and target-local fixed font size/autofit change.
        set_ooxml_text_frame(shape, values, size, role,
                             font_family=policy.get("font_family"),
                             cjk_font_family=policy.get("cjk_font_family"))
        return "\n".join(values)
    # Compatibility path used only by the original tests when constructing a
    # fixture with python-pptx.  Formal deck execution always takes the stdlib
    # branch above; this generic attribute code imports no third-party module.
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = 0
    tf.margin_left = tf.margin_right = Inches(.06)
    tf.margin_top = tf.margin_bottom = Inches(.04)
    for index, value in enumerate(values):
        paragraph = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        paragraph.text = value
        paragraph.level = 0
        paragraph.space_after = int(max(4, size * .25) * 12700) if bullets is not None else 0
        for run in paragraph.runs:
            # Fixture creation historically requested an explicit test font;
            # production OOXML never forces it across edited content.
            if policy.get("font_family"):
                run.font.name = policy["font_family"]
            run.font.size = int(size * 12700)
            run.font.bold = True if role == "title" else None
    return "\n".join(values)


def set_notes(slide, notes, visible):
    text, fields = structured_notes(notes)
    validate_notes_separation(text, visible)
    slide.notes_slide.notes_text_frame.text = text
    return text, fields


def visible_text(slide):
    return "\n".join(shape.text for shape in slide.shapes if getattr(shape, "has_text_frame", False) and shape.text.strip())


def get_binding(operation, content, doc, texts, context, default_scientific=True):
    scientific = operation.get("scientific", default_scientific)
    if not isinstance(scientific, bool):
        raise RevisionError(context + ": scientific must be explicitly true or false.")
    return validate_evidence(operation.get("evidence", []), content, doc, texts, context, require=scientific)


def region_box(spec, operation, prs):
    name = operation.get("region")
    matches = [r for r in spec.get("allowed_regions", []) if r.get("slide_index") == operation.get("slide_index") and r.get("name") == name]
    if len(matches) != 1:
        raise RevisionError("insert_figure requires exactly one whitelisted allowed_regions entry matching current slide_index and region name.")
    values = matches[0].get("rect_in")
    try:
        if not isinstance(values, list) or len(values) != 4:
            raise ValueError
        x, y, w, h = [Inches(float(v)) for v in values]
        if w <= 0 or h <= 0 or x < 0 or y < 0 or x + w > prs.slide_width or y + h > prs.slide_height:
            raise ValueError
    except Exception:
        raise RevisionError("Allowed figure region must be positive [left,top,width,height] inches inside the actual slide.")
    return int(x), int(y), int(w), int(h)


def intersects(a, b):
    return a[0] < b[0] + b[2] and a[0] + a[2] > b[0] and a[1] < b[1] + b[3] and a[1] + a[3] > b[1]


def geometry_collision(a, b):
    """Only 0.1 pt of rounding-level edge overlap is ignored; real area is forbidden."""
    overlap_x = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    overlap_y = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return overlap_x > GEOMETRY_COLLISION_EPSILON_EMU and overlap_y > GEOMETRY_COLLISION_EPSILON_EMU


def assert_geometry_collision_free(slide, target, rect):
    for other in slide.shapes:
        if int(other.shape_id) == int(target.shape_id):
            continue  # The target may occupy any part of its own original region.
        occupied = bool(getattr(other, "has_text_frame", False) and other.text.strip()) or getattr(other, "shape_type", None) == 13
        if occupied and geometry_collision(rect, [int(other.left), int(other.top), int(other.width), int(other.height)]):
            raise RevisionError("set_shape_geometry rect overlaps occupied non-target shape %s; choose a collision-free layout-safe region." % other.name)


def insert_clip(slide, operation, region, doc, evidence, staging, op_id):
    x, y, w, h = region
    for shape in slide.shapes:
        if not intersects((x, y, w, h), [int(shape.left), int(shape.top), int(shape.width), int(shape.height)]):
            continue
        occupied = bool(getattr(shape, "has_text_frame", False) and shape.text.strip()) or getattr(shape, "shape_type", None) == 13
        if occupied:
            raise RevisionError("Allowed figure region overlaps occupied non-target shape %s; choose an actually free region rather than layering over content." % shape.name)
    item = evidence["evidence"][0]
    page = doc[item["page"] - 1]
    bbox = operation.get("pdf_bbox", item.get("source_bbox"))
    if bbox != item.get("source_bbox"):
        raise RevisionError("insert_figure pdf_bbox must equal the validated evidence source_bbox.")
    asset_name = "%s-op-%02d-source.png" % (op_id, operation["_index"] + 1)
    asset_path = staging / asset_name
    rendered = page.render_clip(bbox, 300, asset_path)
    ratio = rendered["width"] / rendered["height"]
    width, height = w, int(w / ratio)
    if height > h:
        height, width = h, int(h * ratio)
    if width < Inches(1.0) or height < Inches(.55):
        raise RevisionError("Figure region is too small for a legible source clip; refusing miniaturization/cropping.")
    # Full source captions can be present yet unreadable after extreme scaling.
    # Poppler supplies actual word boxes; their heights are a conservative
    # glyph-box estimate, not a fabricated PDF font-size claim.
    scale_pt = (width / 914400.0 * 72.0) / float(bbox[2] - bbox[0])
    source_heights = [value for value in page.word_heights(bbox) if value > 0]
    effective_min = min(source_heights) * scale_pt if source_heights else None
    source_text_min = max(8.5, float(operation.get("source_text_min_pt", 8.5)))
    if effective_min is not None and effective_min + .05 < source_text_min:
        # 0.05 pt tolerance reflects PDF bbox decimal rounding; genuinely
        # miniature clips are many points below the threshold.
        raise RevisionError("Source clip text/caption would render at only %.2f pt; enlarge the whitelisted region or choose a justified tighter full-caption crop, never miniaturize it." % effective_min)
    left, top = x + int((w - width) / 2), y + int((h - height) / 2)
    picture = slide.shapes.add_picture(str(asset_path), left, top, width=width, height=height)
    identity = item.get("figure") or item.get("table") or "source visual"
    picture.name = "Source clip: %s [%s-%02d]" % (identity, op_id, operation["_index"] + 1)
    return picture, {"path": "assets/" + asset_name, "sha256": sha(asset_path), "stage_path": str(asset_path),
                     "pdf_page": item["page"], "pdf_bbox": list(bbox),
                     "clip_pixels_at_300dpi": rendered["clip_pixels"], "rendered_pixel_size": [rendered["width"], rendered["height"]],
                     "display_bbox_emu": [left, top, width, height],
                     "minimum_effective_source_text_pt": round(effective_min, 3) if effective_min is not None else None,
                     "effective_text_estimate_basis": "minimum Poppler word-bbox height scaled by actual picture width",
                     "source_text_min_pt": source_text_min}


def insert_picture_asset(slide, operation, prs, staging, op_id):
    """Place an inventoried PNG/JPEG/etc asset with aspect-preserving contain fit."""
    raw_path = operation.get("image_path")
    if not isinstance(raw_path, str) or not raw_path:
        raise RevisionError("insert_picture requires an explicit inventoried image_path.")
    source = Path(raw_path).expanduser()
    if not source.is_absolute():
        base = operation.get("_spec_dir")
        source = (Path(base) if base else Path.cwd()) / source
    if not source.is_file():
        raise RevisionError("insert_picture image_path does not exist: " + str(source))
    data = source.read_bytes()
    digest = sha_bytes(data)
    expected = operation.get("image_sha256")
    if expected is not None and str(expected).lower() != digest:
        raise RevisionError("insert_picture image bytes differ from the inventoried source SHA-256.")
    kind, content_type = ShapeCollection._image_kind(data, source.suffix)
    pixels = ShapeCollection.image_dimensions(data, kind)
    rect = geometry_rect_emu(operation.get("rect_in"), prs)
    for shape in slide.shapes:
        occupied = bool(getattr(shape, "has_text_frame", False) and shape.text.strip()) or getattr(shape, "shape_type", None) == 13
        if occupied and geometry_collision(rect, [int(shape.left), int(shape.top), int(shape.width), int(shape.height)]):
            raise RevisionError("insert_picture rect overlaps occupied non-target shape %s; choose a free region." % shape.name)
    x, y, w, h = rect
    if pixels is not None:
        native_w, native_h = pixels
        source_aspect = native_w / float(native_h)
        basis = "actual image header dimensions"
    else:
        source_aspect = operation.get("source_aspect_ratio")
        basis = "recorded source display bbox aspect (raster dimensions unavailable)"
        if not isinstance(source_aspect, (int, float)) or not math.isfinite(float(source_aspect)) or source_aspect <= 0:
            raise RevisionError("Image dimensions could not be decoded and no positive source_aspect_ratio was supplied.")
        source_aspect = float(source_aspect)
    if operation.get("fill_rect") is True:
        raise RevisionError("insert_picture uses aspect-preserving contain; explicit crop/fill_rect is not supported by this portable layer.")
    width, height = w, int(round(w / source_aspect))
    if height > h:
        height, width = h, int(round(h * source_aspect))
    if width < Inches(0.35) or height < Inches(0.35):
        raise RevisionError("insert_picture would miniaturize the asset below a legible size.")
    left, top = x + int((w - width) / 2), y + int((h - height) / 2)
    tag = operation.get("_asset_tag") or ("%s-op-%02d" % (op_id, operation["_index"] + 1))
    asset_name = "%s-source.%s" % (tag, kind)
    asset_path = staging / asset_name
    asset_path.write_bytes(data)
    picture = slide.shapes.add_picture(str(asset_path), left, top, width=width, height=height,
                                       name=operation.get("name") or source.name)
    display_aspect = width / float(height)
    maximum = float(operation.get("max_aspect_ratio_error", 0.002))
    relative_error = abs(display_aspect - source_aspect) / source_aspect
    if relative_error > maximum + 1e-12:
        raise RevisionError("insert_picture realized aspect error %.9g exceeds %.9g." % (relative_error, maximum))
    return picture, {"path": "assets/" + asset_name, "sha256": digest, "stage_path": str(asset_path),
                     "source_path": str(source), "kind": kind, "bytes": len(data),
                     "native_pixel_size": list(pixels) if pixels else None,
                     "source_aspect_ratio": source_aspect, "aspect_basis": basis,
                     "display_aspect_ratio": display_aspect, "aspect_relative_error": relative_error,
                     "requested_rect_emu": list(rect), "display_bbox_emu": [left, top, width, height],
                     "fit_mode": "aspect-preserving contain; no stretch or crop",
                     "source": copy.deepcopy(operation.get("source"))}


def add_slide_with_unique_part(prs, layout):
    """Allocate a first-free slide part and a stable never-current/retired ID."""
    return prs.add_slide(layout)


def reorder_slide(prs, old_index, new_index):
    prs.move_slide(old_index, new_index)


def delete_slide(prs, index):
    prs.delete_slide(index)


def apply_operations(prs, spec, gold, doc, texts, policy, format_policy, staging, op_id, spec_dir=None):
    operations = spec.get("operations", [])
    if not isinstance(operations, list):
        raise RevisionError("operations must be an ordered array.")
    applied, assets, allowed_visible, allowed_notes, allowed_inserts = [], [], set(), set(), set()
    allowed_geometry = set()
    target_categories = {}
    added, deleted, moved = set(), set(), set()
    # Pre-compute per-layout asset top limits so title-avoidance geometry is identical
    # for every slide sharing a real layout (batch consistency, not per-page drift).
    layout_asset_tops = {}
    for pre_operation in operations:
        if not isinstance(pre_operation, dict) or pre_operation.get("op") != "add_slide":
            continue
        try:
            pre_layout = choose_layout(prs, pre_operation.get("layout"))
        except Exception:
            continue
        for asset_key in ("images", "charts"):
            for asset_spec in pre_operation.get(asset_key) or []:
                rect = asset_spec.get("rect_in") if isinstance(asset_spec, dict) else None
                if isinstance(rect, list) and len(rect) == 4:
                    layout_asset_tops.setdefault(pre_layout.partname, []).append(float(rect[1]))
    for index, operation in enumerate(operations):
        if not isinstance(operation, dict) or not operation.get("op"):
            raise RevisionError("Each operation needs an explicit op; no global beautification/reordering is inferred.")
        operation = copy.deepcopy(operation)
        operation["_index"] = index
        kind = operation["op"]
        record = {"operation_index": index, "op": kind}
        if kind == "add_slide":
            at = operation.get("at_index")
            if not isinstance(at, int) or not 1 <= at <= len(prs.slides) + 1:
                raise RevisionError("add_slide.at_index must be an explicit valid 1-based insertion position.")
            layout = choose_layout(prs, operation.get("layout"))
            direct_record = None
            direct_source_index = operation.get("source_slide_index")
            content_mode = operation.get("content_mode", "edit")
            if direct_source_index is not None:
                source_deck_path = Path(str(operation.get("source_deck", ""))).expanduser()
                if not source_deck_path.is_file():
                    raise RevisionError("Direct-import source deck is missing: %s" % source_deck_path)
                source_prs = open_presentation(source_deck_path)
                slide, direct_record = import_source_slide(prs, source_prs, int(direct_source_index), layout)
            else:
                slide = add_slide_with_unique_part(prs, layout)
            reorder_slide(prs, len(prs.slides), at)
            added.add(int(slide.slide_id))
            title = find_imported_text_shape(slide, "title") if direct_record else find_placeholder(slide, "title")
            body = find_imported_text_shape(slide, "body", exclude=title) if direct_record else find_placeholder(slide, "body")
            fallbacks = list(direct_record.get("fallbacks", [])) if direct_record else []
            direct_keep = direct_record is not None and content_mode == "keep"
            if title is None and not direct_keep:
                title = make_fallback_textbox(slide, prs, "title")
                fallbacks.append({"role": "title", "shape_id": int(title.shape_id), "shape_name": title.name,
                                  "reason": "selected real layout has no title placeholder; editable fallback created"})
            if body is None and not direct_keep:
                body = make_fallback_textbox(slide, prs, "body")
                fallbacks.append({"role": "body", "shape_id": int(body.shape_id), "shape_name": body.name,
                                  "reason": "selected real layout has no body/object/subtitle placeholder; editable fallback created"})
            for role, shape in (("title", title), ("body", body)):
                if shape is not None and min(int(shape.width), int(shape.height)) <= 0:
                    # Real templates can carry zero-height/zero-width inherited placeholder
                    # geometry. Apply a recorded, consistent editable rectangle to the actual
                    # placeholder (inheritance preserved) instead of rejecting the whole case.
                    left_margin = Inches(0.7)
                    usable_width = max(Inches(1.0), int(prs.slide_width) - 2 * left_margin)
                    if role == "title":
                        left, top = left_margin, Inches(0.45)
                        height = min(Inches(0.95), max(Inches(0.5), int(prs.slide_height) * 0.18))
                    else:
                        left = left_margin
                        top = min(Inches(1.55), max(Inches(1.1), int(prs.slide_height) * 0.22))
                        height = max(Inches(1.0), int(prs.slide_height) - top - Inches(0.65))
                    shape.left, shape.top, shape.width, shape.height = left, top, usable_width, height
                    fallbacks.append({"role": role, "shape_id": int(shape.shape_id), "shape_name": shape.name,
                                      "reason": "inherited placeholder had zero width/height; recorded editable fallback geometry applied",
                                      "rect_emu": [int(left), int(top), int(usable_width), int(height)]})
            if "title_rect_in" in operation and title is not None:
                values = operation["title_rect_in"]
                if not isinstance(values, list) or len(values) != 4:
                    raise RevisionError("title_rect_in must be [left,top,width,height] inches.")
                title.left, title.top, title.width, title.height = [Inches(float(x)) for x in values]
            if "body_rect_in" in operation and body is not None:
                values = operation["body_rect_in"]
                if not isinstance(values, list) or len(values) != 4:
                    raise RevisionError("body_rect_in must be [left,top,width,height] inches.")
                body.left, body.top, body.width, body.height = [Inches(float(x)) for x in values]
            # Keep the title clear of explicitly placed image/chart regions: when a
            # fallback/taller title would dip into the topmost asset, reduce only its
            # height (never move the asset, never shrink text below policy).
            asset_tops = []
            for asset_key in ("images", "charts"):
                for asset_spec in operation.get(asset_key) or []:
                    rect = asset_spec.get("rect_in") if isinstance(asset_spec, dict) else None
                    if isinstance(rect, list) and len(rect) == 4:
                        asset_tops.append(float(rect[1]))
            asset_tops.extend(layout_asset_tops.get(layout.partname, []))
            if asset_tops and title is not None:
                min_asset_top = min(asset_tops)
                title_bottom = (int(title.top) + int(title.height)) / 914400.0
                if title_bottom > min_asset_top:
                    new_height = max(Inches(0.5), Inches(min_asset_top) - int(title.top) - Inches(0.06))
                    if new_height < int(title.height):
                        title.height = new_height
                        fallbacks.append({"role": "title", "shape_id": int(title.shape_id), "shape_name": title.name,
                                          "reason": "title height reduced so its bottom stays above the topmost image/chart region",
                                          "asset_top_in": min_asset_top})
            if not isinstance(operation.get("title"), str) or not operation["title"].strip() or not isinstance(operation.get("claim"), str) or not operation["claim"].strip():
                raise RevisionError("add_slide requires a concise title and central claim authored from actual evidence.")
            bullets = operation.get("bullets")
            content = "\n".join([operation["title"], operation["claim"]] + (bullets if isinstance(bullets, list) else []))
            binding = get_binding(operation, content, doc, texts, "add_slide %d" % (index + 1))
            if direct_keep:
                # keep is a verified preservation contract, not metadata. Every final
                # title/bullet claimed as unchanged must occur in the actual source slide.
                source_compact = compact(direct_record.get("source_visible_text", ""))
                for unchanged_text in [operation["title"]] + (bullets if isinstance(bullets, list) else []):
                    if compact(unchanged_text) not in source_compact:
                        raise RevisionError("content_mode=keep but final title/bullet differs from the imported source slide; use edit or restore the source text.")
                record["keep_verified_against_source_text"] = True
            else:
                if title is None:
                    raise RevisionError("Editable imported/new slide has no title target.")
                set_shape_text(title, operation["title"], None, policy, "title")
                if body is None:
                    raise RevisionError("Editable imported/new slide has no body target.")
                if bullets:
                    set_shape_text(body, "", bullets, policy, "body")
                elif isinstance(bullets, list):
                    # A deliberately bullet-free page (e.g. cover) must still show its claim
                    # as an editable body/subtitle paragraph instead of rendering blank.
                    set_shape_text(body, operation["claim"], None, policy, "body")
                else:
                    raise RevisionError("add_slide requires bullets as an explicit array.")
            page = {"slide_id": int(slide.slide_id), "slide_index": at, "layout": layout.name, "title": operation["title"],
                    "claim": operation["claim"], "shape_evidence": [], "figure_evidence": [], "picture_assets": [],
                    "fallback_placeholders": fallbacks, "notes_evidence": None}
            gold["pages"].insert(at - 1, page)
            if title is not None:
                bind_shape(page, title, binding)
            if body is not None:
                bind_shape(page, body, binding, operation["claim"])
            if direct_record:
                record["imported_source_slide"] = {key: value for key, value in direct_record.items()
                                                   if key not in ("source_visible_text", "source_notes")}
                record["content_mode"] = content_mode
                page["imported_payloads_identical"] = direct_record.get("all_copied_payloads_identical")
                page.setdefault("chart_assets", []).extend(direct_record.get("chart_assets", []))
            image_specs = operation.get("images") or []
            if direct_record:
                image_specs = [spec for spec in image_specs
                               if not (isinstance(spec, dict) and isinstance(spec.get("source"), dict)
                                       and spec["source"].get("kind") == "starting_deck_media"
                                       and int(spec["source"].get("slide_index", -1)) == int(direct_source_index))]
            if not isinstance(image_specs, list):
                raise RevisionError("add_slide.images must be an explicit array when supplied.")
            for image_index, image_spec in enumerate(image_specs, 1):
                if not isinstance(image_spec, dict):
                    raise RevisionError("add_slide.images[%d] must be an object." % (image_index - 1))
                image_operation = copy.deepcopy(image_spec)
                image_operation.update({"_index": operation["_index"],
                                        "_asset_tag": "%s-op-%02d-img-%02d" % (op_id, operation["_index"] + 1, image_index)})
                picture, asset = insert_picture_asset(slide, image_operation, prs, staging, op_id)
                assets.append(asset)
                page.setdefault("picture_assets", []).append(
                    {"shape_id": int(picture.shape_id), "shape_name": picture.name,
                     **{k: v for k, v in asset.items() if k not in ("stage_path", "source_path")}})
                allowed_inserts.add((int(slide.slide_id), int(picture.shape_id)))
                record.setdefault("inserted_pictures", []).append(
                    {"shape_id": int(picture.shape_id), "shape_name": picture.name, "asset_sha256": asset["sha256"],
                     "display_bbox_emu": asset["display_bbox_emu"], "source": asset.get("source")})
            chart_specs = operation.get("charts") or []
            if direct_record:
                chart_specs = [spec for spec in chart_specs
                               if not (isinstance(spec, dict)
                                       and Path(str(spec.get("source_deck", ""))).expanduser() == source_deck_path
                                       and int(spec.get("source_slide_index", -1)) == int(direct_source_index))]
            if not isinstance(chart_specs, list):
                raise RevisionError("add_slide.charts must be an explicit array when supplied.")
            for chart_index, chart_spec in enumerate(chart_specs, 1):
                if not isinstance(chart_spec, dict):
                    raise RevisionError("add_slide.charts[%d] must be an object." % (chart_index - 1))
                rect = chart_spec.get("rect_in")
                if not isinstance(rect, list) or len(rect) != 4:
                    raise RevisionError("add_slide.charts[%d] needs rect_in [left,top,width,height] inches." % (chart_index - 1))
                source_deck = Path(str(chart_spec.get("source_deck", ""))).expanduser()
                if not source_deck.is_file():
                    raise RevisionError("Native chart source deck is missing: %s" % source_deck)
                chart_shape, chart_asset = slide.shapes.add_chart(
                    source_deck, int(chart_spec["source_slide_index"]), int(chart_spec["source_shape_id"]),
                    Inches(float(rect[0])), Inches(float(rect[1])), Inches(float(rect[2])), Inches(float(rect[3])),
                    name="Imported native chart %d" % chart_index)
                chart_asset = dict(chart_asset)
                chart_asset["source"] = chart_spec.get("source")
                chart_asset["source_deck"] = str(source_deck)
                chart_asset["source_deck_sha256"] = chart_spec.get("source_deck_sha256")
                page.setdefault("chart_assets", []).append(
                    {"shape_id": int(chart_shape.shape_id), "shape_name": chart_shape.name, **chart_asset})
                allowed_inserts.add((int(slide.slide_id), int(chart_shape.shape_id)))
                record.setdefault("inserted_charts", []).append(
                    {"shape_id": int(chart_shape.shape_id), "shape_name": chart_shape.name,
                     "source_chart_part": chart_asset.get("source_chart_part"),
                     "target_chart_part": chart_asset.get("target_chart_part"),
                     "copied_parts": chart_asset.get("copied_parts"),
                     "display_bbox_emu": chart_asset.get("display_bbox_emu"),
                     "source_bbox_emu": chart_asset.get("source_bbox_emu")})
            notes = operation.get("notes")
            if notes is None:
                raise RevisionError("Every generated academic slide needs presenter notes distinct from visible content.")
            note_content = notes if isinstance(notes, str) else " ".join(str(notes.get(k, "")) for k in ("transition", "emphasis", "supplemental_evidence"))
            note_binding = get_binding({"scientific": operation.get("notes_scientific", operation.get("scientific", True)),
                                        "evidence": operation.get("notes_evidence", operation.get("evidence", []))},
                                       note_content, doc, texts, "add_slide notes %d" % (index + 1))
            note_text, note_fields = set_notes(slide, notes, visible_text(slide))
            page["notes_evidence"] = {**note_binding, "fields": note_fields}
            allowed_notes.add(int(slide.slide_id))
            record.update({"slide_id": int(slide.slide_id), "at_index": at,
                           "title_shape_id": int(title.shape_id) if title is not None else None,
                           "body_shape_id": int(body.shape_id) if body is not None else None,
                           "fallback_placeholders": fallbacks})
        elif kind in {"replace_text", "replace_bullets", "bind_evidence"}:
            slide = resolve_slide(prs, operation.get("slide_index"))
            target = operation.get("target", {})
            shape = resolve_shape(slide, target)
            target_key = (int(slide.slide_id), int(shape.shape_id))
            if target_categories.get(target_key) == "geometry":
                raise RevisionError("A shape cannot combine text and geometry operations in one revision; split them so each uses a fresh actual precondition hash.")
            target_categories[target_key] = "text"
            before = check_shape_precondition(shape, {**target, **{k: v for k, v in operation.items() if k.startswith("expected_")}})
            if kind == "replace_text" and (not isinstance(operation.get("text"), str) or not operation["text"].strip()):
                raise RevisionError("replace_text requires nonempty text.")
            role = operation.get("font_role", "title" if shape.is_placeholder and "TITLE" in str(shape.placeholder_format.type).upper() and "SUBTITLE" not in str(shape.placeholder_format.type).upper() else "body")
            content = before.get("text", "") if kind == "bind_evidence" else (operation.get("text", "") if kind == "replace_text" else "\n".join(operation.get("bullets", [])))
            content += "\n" + str(operation.get("claim", ""))
            binding = get_binding(operation, content, doc, texts, "%s %d" % (kind, index + 1))
            if kind != "bind_evidence":
                set_shape_text(shape, operation.get("text"), operation.get("bullets") if kind == "replace_bullets" else None, policy, role)
                allowed_visible.add((int(slide.slide_id), int(shape.shape_id)))
            page = gold_page(gold, slide.slide_id)
            bind_shape(page, shape, binding, operation.get("claim"))
            record.update({"slide_id": int(slide.slide_id), "shape_id": int(shape.shape_id), "shape_name": shape.name,
                           "before_text": before.get("text"), "after_text": shape.text})
        elif kind == "set_shape_geometry":
            slide = resolve_slide(prs, operation.get("slide_index"))
            target = operation.get("target", {})
            shape = resolve_shape(slide, target)
            if fixed_template_shape(shape):
                raise RevisionError("set_shape_geometry cannot target FOOTER, slide number, header, date or another fixed template placeholder.")
            target_key = (int(slide.slide_id), int(shape.shape_id))
            if target_categories.get(target_key) == "text":
                raise RevisionError("A shape cannot combine text and geometry operations in one revision; split them so each uses a fresh actual precondition hash.")
            target_categories[target_key] = "geometry"
            if not norm(operation.get("reason")):
                raise RevisionError("set_shape_geometry requires an explicit nonempty operation reason.")
            precondition = {**target, **{k: v for k, v in operation.items() if k.startswith("expected_")}}
            before = check_shape_precondition(shape, precondition)
            # Geometry specs prepared by prepare_spec carry all three redundant
            # actual values.  Even direct formal specs may not pair a correct hash
            # with contradictory supplied text/bbox values.
            if "expected_text" in precondition and precondition["expected_text"] != before.get("text", ""):
                raise RevisionError("Geometry expected_text conflicts with the actual target; refusing a blind edit.")
            if "expected_bbox_emu" in precondition:
                try:
                    supplied_bbox = [int(value) for value in precondition["expected_bbox_emu"]]
                except Exception:
                    raise RevisionError("Geometry expected_bbox_emu must contain four actual integer EMU values.")
                if supplied_bbox != before["bbox_emu"]:
                    raise RevisionError("Geometry expected_bbox_emu conflicts with the actual target; refusing a stale/wrong-shape edit.")
            rect = geometry_rect_emu(operation.get("rect_in"), prs)
            assert_geometry_collision_free(slide, shape, rect)
            page = gold_page(gold, slide.slide_id)
            bindings = [binding for binding in page.get("figure_evidence", [])
                        if int(binding.get("shape_id", -1)) == int(shape.shape_id)]
            if len(bindings) > 1:
                raise RevisionError("Evidence-bound figure identity is duplicated in page-gold; geometry cannot be applied safely.")
            shape.left, shape.top, shape.width, shape.height = rect
            after = shape_record(shape)
            if after["bbox_emu"] != rect:
                raise RevisionError("Stdlib shape geometry did not realize the validated rect exactly; transaction rejected.")
            if after.get("text", "") != before.get("text", ""):
                raise RevisionError("Internal geometry realization changed target text; transaction rejected.")
            aspect = None
            if bindings:
                try:
                    maximum = float(format_policy.get("max_image_aspect_ratio_error", 0.002))
                    if not math.isfinite(maximum) or maximum < 0:
                        raise ValueError
                except (TypeError, ValueError):
                    raise RevisionError("format_policy.max_image_aspect_ratio_error must be a finite nonnegative number.")
                aspect = picture_measurement(slide, shape, True, maximum)
                if not aspect.get("measurable") or aspect.get("pass") is not True:
                    raise RevisionError("Evidence-bound figure geometry changes its native/srcRect aspect beyond the allowed %.9g relative error: %s" %
                                        (maximum, aspect.get("error") or aspect.get("relative_error")))
                bindings[0]["display_bbox_emu"] = list(rect)
            allowed_geometry.add(target_key)
            record.update({"slide_id": int(slide.slide_id), "shape_id": int(shape.shape_id), "shape_name": shape.name,
                           "reason": operation["reason"], "before_rect_emu": before["bbox_emu"], "after_rect_emu": list(rect),
                           "before_rect_in": rect_inches(before["bbox_emu"]), "after_rect_in": rect_inches(rect),
                           "before_text": before.get("text", ""), "after_text": after.get("text", ""),
                           "before_text_sha256": before.get("text_sha256"), "after_text_sha256": after.get("text_sha256"),
                           "operation_realization": {"method": "stdlib Shape.left/top/width/height",
                                                     "requested_rect_in": copy.deepcopy(operation["rect_in"]),
                                                     "realized_rect_emu": list(rect),
                                                     "inherited_xfrm_other_values_preserved": True,
                                                     "collision_epsilon_emu": GEOMETRY_COLLISION_EPSILON_EMU},
                           "figure_aspect": aspect})
        elif kind == "set_notes":
            slide = resolve_slide(prs, operation.get("slide_index"))
            check_slide_precondition(slide, operation)
            content = operation.get("notes") if isinstance(operation.get("notes"), str) else " ".join(str(operation.get("notes", {}).get(k, "")) for k in ("transition", "emphasis", "supplemental_evidence"))
            binding = get_binding(operation, content, doc, texts, "set_notes %d" % (index + 1), default_scientific=False)
            text, fields = set_notes(slide, operation.get("notes"), visible_text(slide))
            page = gold_page(gold, slide.slide_id)
            page["notes_evidence"] = {**binding, "fields": fields}
            allowed_notes.add(int(slide.slide_id))
            record.update({"slide_id": int(slide.slide_id), "after_notes_sha256": sha_bytes(text.encode("utf-8"))})
        elif kind == "insert_figure":
            slide = resolve_slide(prs, operation.get("slide_index"))
            check_slide_precondition(slide, operation)
            raw_evidence = operation.get("evidence")
            if isinstance(raw_evidence, dict):
                operation["evidence"] = [raw_evidence]
            if not isinstance(operation.get("evidence"), list) or len(operation["evidence"]) != 1:
                raise RevisionError("insert_figure needs exactly one nontext evidence object with figure/table identity, quote and bbox.")
            if operation["evidence"][0].get("kind") not in NON_TEXT:
                raise RevisionError("insert_figure evidence kind must be nontext; no placeholder or fake chart is accepted.")
            binding = validate_evidence(operation["evidence"], str(operation["evidence"][0].get("figure") or operation["evidence"][0].get("table") or ""), doc, texts, "insert_figure %d" % (index + 1), require=True)
            region = region_box(spec, operation, prs)
            picture, asset = insert_clip(slide, operation, region, doc, binding, staging, op_id)
            assets.append(asset)
            page = gold_page(gold, slide.slide_id)
            page["figure_evidence"].append({"shape_id": int(picture.shape_id), "shape_name": picture.name, **binding, **{k: v for k, v in asset.items() if k != "stage_path"}})
            allowed_inserts.add((int(slide.slide_id), int(picture.shape_id)))
            record.update({"slide_id": int(slide.slide_id), "shape_id": int(picture.shape_id), "shape_name": picture.name,
                           "pdf_page": asset["pdf_page"], "pdf_bbox": asset["pdf_bbox"], "asset_sha256": asset["sha256"]})
        elif kind == "insert_picture":
            slide = resolve_slide(prs, operation.get("slide_index"))
            check_slide_precondition(slide, operation)
            if spec_dir is not None:
                operation["_spec_dir"] = str(spec_dir)
            picture, asset = insert_picture_asset(slide, operation, prs, staging, op_id)
            assets.append(asset)
            page = gold_page(gold, slide.slide_id)
            page.setdefault("picture_assets", []).append({"shape_id": int(picture.shape_id), "shape_name": picture.name,
                                                          **{k: v for k, v in asset.items() if k not in ("stage_path", "source_path")}})
            allowed_inserts.add((int(slide.slide_id), int(picture.shape_id)))
            record.update({"slide_id": int(slide.slide_id), "shape_id": int(picture.shape_id), "shape_name": picture.name,
                           "asset_sha256": asset["sha256"], "display_bbox_emu": asset["display_bbox_emu"],
                           "source_aspect_ratio": asset["source_aspect_ratio"], "aspect_basis": asset["aspect_basis"],
                           "aspect_relative_error": asset["aspect_relative_error"]})
        elif kind == "delete_slide":
            slide = resolve_slide(prs, operation.get("slide_index"))
            check_slide_precondition(slide, operation)
            slide_id = int(slide.slide_id)
            delete_slide(prs, operation["slide_index"])
            gold["pages"] = [p for p in gold["pages"] if p["slide_id"] != slide_id]
            deleted.add(slide_id)
            record.update({"slide_id": slide_id, "deleted_index": operation["slide_index"]})
        elif kind == "move_slide":
            old = operation.get("from_index")
            new = operation.get("to_index")
            slide = resolve_slide(prs, old)
            check_slide_precondition(slide, operation)
            if not isinstance(new, int) or not 1 <= new <= len(prs.slides) or new == old:
                raise RevisionError("move_slide requires a distinct valid explicit to_index.")
            slide_id = int(slide.slide_id)
            reorder_slide(prs, old, new)
            page = gold_page(gold, slide_id)
            gold["pages"].remove(page)
            gold["pages"].insert(new - 1, page)
            moved.add(slide_id)
            record.update({"slide_id": slide_id, "from_index": old, "to_index": new})
        else:
            raise RevisionError("Unsupported op %r. No hidden global rewrite/beautification exists." % kind)
        record["status"] = "applied_in_candidate"
        applied.append(record)
    for i, page in enumerate(gold["pages"], 1):
        page["slide_index"] = i
    return {"applied_operations": applied, "assets": assets,
            "permissions": {"visible_shapes": sorted(allowed_visible), "geometry_shapes": sorted(allowed_geometry),
                            "notes_slides": sorted(allowed_notes), "inserted_shapes": sorted(allowed_inserts),
                            "added_slides": sorted(added), "deleted_slides": sorted(deleted), "moved_slides": sorted(moved)}}


def protected_parts(path):
    result = {}
    try:
        with zipfile.ZipFile(path) as archive:
            for name in archive.namelist():
                if name.startswith(PKG_PREFIXES) and name.endswith(".xml"):
                    result[name] = sha_bytes(archive.read(name))
    except Exception as exc:
        raise RevisionError("Cannot audit template package parts: %s" % exc)
    return result


def geometry_xml_identities(path):
    prs = open_presentation(path)
    return {(int(slide.slide_id), int(shape.shape_id)): geometry_invariant_xml_sha256(shape)
            for slide in prs.slides for shape in slide.shapes}


def enforce_candidate(base_path, candidate, base_sem, after_sem, permissions, official, restore=False,
                      intermediate_template_clearing=False):
    if [base_sem["slide_width"], base_sem["slide_height"]] != [after_sem["slide_width"], after_sem["slide_height"]]:
        raise RevisionError("Slide size changed; transaction rejected.")
    before_parts, after_parts = protected_parts(base_path), protected_parts(candidate)
    for name, digest in before_parts.items():
        if after_parts.get(name) != digest:
            raise RevisionError("Original master/layout/theme XML changed: " + name)
    if len(after_sem["slides"]) != official["target_slide_count"]:
        clearing_only = (intermediate_template_clearing and not permissions.get("added_slides") and
                         not permissions.get("inserted_shapes") and
                         len(after_sem["slides"]) < len(base_sem["slides"]))
        if not clearing_only:
            raise RevisionError("Official target_slide_count is %s, candidate has %s; refusing automatic deletion/addition." % (official["target_slide_count"], len(after_sem["slides"])))
    if restore:
        return
    before = {s["slide_id"]: s for s in base_sem["slides"]}
    after = {s["slide_id"]: s for s in after_sem["slides"]}
    if set(before) & set(permissions["added_slides"]):
        raise RevisionError("An added slide reused an existing stable slide ID.")
    allowed_deleted = set(permissions["deleted_slides"])
    geometry_permissions = {tuple(item) for item in permissions.get("geometry_shapes", [])}
    before_xml = geometry_xml_identities(base_path) if geometry_permissions else {}
    after_xml = geometry_xml_identities(candidate) if geometry_permissions else {}
    if set(before) - set(after) != allowed_deleted:
        raise RevisionError("A slide outside explicit delete_slide operations disappeared.")
    if set(after) - set(before) != set(permissions["added_slides"]):
        raise RevisionError("An undeclared slide was added.")
    for slide_id in set(before) & set(after):
        a, b = before[slide_id], after[slide_id]
        if a["layout_partname"] != b["layout_partname"]:
            raise RevisionError("Existing slide layout relation changed on slide_id %s." % slide_id)
        if a["notes"] != b["notes"] and slide_id not in permissions["notes_slides"]:
            raise RevisionError("Notes changed on a non-target slide_id %s." % slide_id)
        am = {s["shape_id"]: s for s in a["shapes"]}
        bm = {s["shape_id"]: s for s in b["shapes"]}
        changed = {sid for sid in set(am) & set(bm) if am[sid] != bm[sid]}
        removed = set(am) - set(bm)
        inserted = set(bm) - set(am)
        allowed_text = {sid for sid0, sid in permissions["visible_shapes"] if sid0 == slide_id}
        allowed_geometry = {sid for sid0, sid in geometry_permissions if sid0 == slide_id}
        allowed_changed = allowed_text | allowed_geometry
        allowed_inserted = {sid for sid0, sid in permissions["inserted_shapes"] if sid0 == slide_id}
        if changed - allowed_changed or removed or inserted - allowed_inserted:
            raise RevisionError("Out-of-scope slide/shape mutation detected on slide_id %s." % slide_id)
        for sid in changed:
            if sid in allowed_geometry:
                if sid in allowed_text:
                    raise RevisionError("Text and geometry permissions overlap on one shape; split the revision and refresh its hash.")
                if "FOOTER" in am[sid].get("placeholder", {}).get("type", "") or any(
                        fixed in am[sid].get("placeholder", {}).get("type", "") for fixed in ("SLIDE_NUMBER", "HEADER", "DATE")):
                    raise RevisionError("Fixed template placeholder geometry is forbidden on slide_id %s shape_id %s." % (slide_id, sid))
                ignored = {"bbox_emu", "position_hash", "xml_sha256", "expected_shape_hash"}
                semantic_drift = sorted(key for key in set(am[sid]) | set(bm[sid])
                                        if key not in ignored and am[sid].get(key) != bm[sid].get(key))
                if semantic_drift:
                    raise RevisionError("Geometry target changed non-geometry semantics %s on slide_id %s shape_id %s." %
                                        (semantic_drift, slide_id, sid))
                if before_xml.get((slide_id, sid)) != after_xml.get((slide_id, sid)):
                    raise RevisionError("Geometry target changed non-geometry XML/style/xfrm state on slide_id %s shape_id %s." % (slide_id, sid))
                continue
            # Text/runs may change only on visible_shapes; identity, geometry and
            # image bytes remain fixed exactly as in the original contract.
            keys = ("shape_id", "name", "shape_type", "bbox_emu", "rotation", "is_placeholder", "image_sha256")
            if any(am[sid].get(k) != bm[sid].get(k) for k in keys):
                raise RevisionError("Target local text edit changed shape identity/geometry/image on slide_id %s shape_id %s." % (slide_id, sid))


def evidence_map(gold, deck_hash):
    return {"schema": "evidence-map/1", "deck_sha256": deck_hash, "source_pdf": gold["source_pdf"],
            "source_pdf_sha256": gold["source_pdf_sha256"], "pages": gold["pages"],
            "scientific_quality": "not assessed by technical evidence checks"}


def restore_copy(out, entries, target, staging):
    matches = [entry for entry in entries if entry["id"] == target]
    if len(matches) != 1:
        raise RevisionError("restore_version must name an actual immutable earlier revision.")
    candidate = staging / "candidate.pptx"
    shutil.copyfile(out / matches[0]["snapshot"], candidate)
    gold = load(out / matches[0]["gold"])
    return candidate, gold, matches[0]


def revise(spec_path, out):
    spec = load(spec_path)
    if not isinstance(spec, dict):
        raise RevisionError("revision-spec root must be an object.")
    out.mkdir(parents=True, exist_ok=True)
    history, entries = validate_history(out)
    official, policy, minima, format_policy = inherit_constraints(spec, entries, out)
    base_path = resolve(spec_path.parent, spec.get("base_deck"))
    pdf_path = resolve(spec_path.parent, spec.get("source_pdf"))
    if spec.get("base_deck_sha256") != sha(base_path):
        raise RevisionError("base deck hash precondition failed; the actual base differs from the requested revision base.")
    if spec.get("source_pdf_sha256") != sha(pdf_path):
        raise RevisionError("source_pdf hash precondition failed; evidence will not be applied to a different source.")
    if entries:
        if base_path.resolve() != (out / "presentation.pptx").resolve() or sha(base_path) != entries[-1]["snapshot_sha256"]:
            raise RevisionError("With existing history, base_deck must be the exact current output presentation.pptx.")
    adaptation = inherit_adaptation(spec, entries, out, spec_path, base_path,
                                    spec["base_deck_sha256"], official)
    expected_id = "v%03d" % (len(entries) + 1)
    expected_parent = entries[-1]["id"] if entries else None
    if spec.get("id") != expected_id or spec.get("parent") != expected_parent:
        raise RevisionError("Revision id/parent must be %s/%s; restore is a new revision, never an overwritten old ID." % (expected_id, expected_parent))
    if not norm(spec.get("reason")):
        raise RevisionError("Every revision needs an explicit agent/user reason.")
    restoring = bool(spec.get("restore_version"))
    if restoring and spec.get("operations"):
        raise RevisionError("A restore revision must not combine restore_version with edit operations.")
    if not restoring and not isinstance(spec.get("operations"), list):
        raise RevisionError("Normal revision requires an operations array (empty is allowed only when intentionally recording an unchanged version).")
    base_prs = open_presentation(base_path)
    base_sem = deck_semantics(base_prs)
    doc, texts = pdf_page_texts(pdf_path)
    try:
        with tempfile.TemporaryDirectory(prefix="academic-ppt-revision-") as temp:
            staging = Path(temp)
            if restoring:
                candidate, gold, restored_entry = restore_copy(out, entries, spec["restore_version"], staging)
                candidate_prs = open_presentation(candidate)
                after_sem = deck_semantics(candidate_prs)
                restore_base_sem = deck_semantics(open_presentation(out / restored_entry["snapshot"]))
                if object_hash(core_semantics(after_sem)) != object_hash(core_semantics(restore_base_sem)) or sha(candidate) != restored_entry["snapshot_sha256"]:
                    raise RevisionError("Restore source snapshot no longer matches its original core content/hash.")
                tracking = {"applied_operations": [{"operation_index": 0, "op": "restore", "restore_version": spec["restore_version"], "status": "applied_in_candidate"}],
                            "assets": [], "permissions": {"visible_shapes": [], "geometry_shapes": [], "notes_slides": [], "inserted_shapes": [], "added_slides": [], "deleted_slides": [], "moved_slides": []}}
                enforce_candidate(base_path, candidate, base_sem, after_sem, tracking["permissions"], official, restore=True)
            else:
                candidate = staging / "candidate.pptx"
                prs = open_presentation(base_path)
                if entries:
                    gold = load(out / entries[-1]["gold"])
                else:
                    gold = base_gold(prs, pdf_path, sha(pdf_path))
                gold = copy.deepcopy(gold)
                if gold.get("source_pdf_sha256") != sha(pdf_path):
                    raise RevisionError("A revision cannot silently switch source PDF; start a separately identified evidence lineage.")
                tracking = apply_operations(prs, spec, gold, doc, texts, policy, format_policy, staging, expected_id, spec_dir=spec_path.parent)
                prs.save(str(candidate))
                after_sem = deck_semantics(open_presentation(candidate))
                enforce_candidate(base_path, candidate, base_sem, after_sem, tracking["permissions"], official,
                                  intermediate_template_clearing=bool(spec.get("intermediate_template_clearing")))
            deck_hash = sha(candidate)
            core_hash = object_hash(core_semantics(after_sem))
            gold["source_pdf"], gold["source_pdf_sha256"] = str(pdf_path), sha(pdf_path)
            gold["core_sha256"] = core_hash
            diff = diff_semantics(base_sem, after_sem)
            diff.update({"schema": "slide-diff/1", "revision_id": expected_id, "parent": expected_parent,
                         "base_deck": str(base_path), "base_sha256": sha(base_path), "current_sha256": deck_hash,
                         "operations": copy.deepcopy(spec.get("operations", [])),
                         "applied_operations": copy.deepcopy(tracking["applied_operations"]),
                         "comparison": "stable slide_id/shape_id semantics, full before/after records; index shifts are explicit"})
            frozen = copy.deepcopy(spec)
            frozen.update({"base_deck": str(base_path), "source_pdf": str(pdf_path), "official": official,
                           "font_policy": policy, "font_minima": minima, "format_policy": format_policy,
                           "case_id": str(spec.get("case_id", load(out / "revision.json").get("case_id", "") if entries else ""))})
            if adaptation is not None:
                frozen["adaptation"] = copy.deepcopy(adaptation)
            spec_staged, diff_staged, gold_staged = staging / "spec.json", staging / "diff.json", staging / "gold.json"
            dump(spec_staged, frozen)
            dump(diff_staged, diff)
            dump(gold_staged, gold)
            created = datetime.now(timezone.utc).isoformat()
            revision = {"schema": "academic-ppt-revision/1", "id": expected_id, "parent": expected_parent,
                        "reason": spec["reason"], "case_id": frozen["case_id"], "created_utc": created,
                        "official": official, "font_policy": policy, "font_minima": minima, "format_policy": format_policy,
                        "source": {"base_deck": str(base_path), "base_deck_sha256": sha(base_path),
                                   "source_pdf": str(pdf_path), "source_pdf_sha256": sha(pdf_path)},
                        "sources": [{"path": str(base_path), "sha256": sha(base_path)}, {"path": str(pdf_path), "sha256": sha(pdf_path)}],
                        "operations": copy.deepcopy(spec.get("operations", [])),
                        "restore_version": spec.get("restore_version"),
                        "uncertainty": spec.get("uncertainty", []),
                        "changes": {"applied_operations": tracking["applied_operations"], "permissions": tracking["permissions"],
                                    "changed_page_count": len(diff["changed_pages"]), "slide_diff": "versions/%s.diff.json" % expected_id},
                        "snapshot": {"path": "presentation.pptx", "sha256": deck_hash, "core_sha256": core_hash},
                        "history": "history.json", "page_gold": "page-gold.json", "evidence_map": "evidence-map.json",
                        "scientific_quality": "not assessed; no passage of technical checks certifies scientific quality"}
            if adaptation is not None:
                revision["adaptation"] = copy.deepcopy(adaptation)
            if spec.get("intermediate_template_clearing"):
                revision["intermediate_template_clearing"] = True
            revision_staged = staging / "revision.json"
            dump(revision_staged, revision)
            entry = {"id": expected_id, "parent": expected_parent, "reason": spec["reason"], "created_utc": created,
                     "snapshot": "versions/%s.pptx" % expected_id, "snapshot_sha256": deck_hash, "core_sha256": core_hash,
                     "revision": "versions/%s.revision.json" % expected_id, "revision_sha256": sha(revision_staged),
                     "spec": "versions/%s.spec.json" % expected_id, "revision_spec_sha256": sha(spec_staged),
                     "diff": "versions/%s.diff.json" % expected_id, "slide_diff_sha256": sha(diff_staged),
                     "gold": "versions/%s.gold.json" % expected_id, "page_gold_sha256": sha(gold_staged),
                     "base_deck_sha256": sha(base_path), "restore_version": spec.get("restore_version"),
                     "official": official, "case_id": frozen["case_id"]}
            entry["chain_hash"] = history_entry_hash(entry, entries[-1]["chain_hash"] if entries else None)
            # Commit only after every content, source, package and scope precondition passed.
            # When base_deck is output/presentation.pptx, the commit intentionally
            # replaces that path, so source immutability must be checked beforehand.
            if sha(base_path) != spec["base_deck_sha256"] or sha(pdf_path) != spec["source_pdf_sha256"]:
                raise RevisionError("A source input changed while the candidate was prepared; transaction rejected before commit.")
            if adaptation is not None:
                for role in ("source_starting_deck", "target_template"):
                    selected = adaptation[role]
                    if sha(selected["path"]) != selected["sha256"]:
                        raise RevisionError("Adaptation %s changed during candidate preparation; transaction rejected." % role)
            versions = out / "versions"
            versions.mkdir(exist_ok=True)
            for staged, relative in ((candidate, entry["snapshot"]), (revision_staged, entry["revision"]),
                                     (spec_staged, entry["spec"]), (diff_staged, entry["diff"]), (gold_staged, entry["gold"])):
                destination = out / relative
                if destination.exists():
                    raise RevisionError("Immutable version destination already exists: " + relative)
                atomic_copy(staged, destination)
                readonly(destination)
            for asset in tracking["assets"]:
                destination = out / asset["path"]
                destination.parent.mkdir(exist_ok=True)
                atomic_copy(asset["stage_path"], destination)
                if sha(destination) != asset["sha256"]:
                    raise RevisionError("Committed source clip hash mismatch.")
                readonly(destination)
            atomic_copy(candidate, out / "presentation.pptx")
            for relative, staged in (("revision.json", revision_staged), ("revision-spec.json", spec_staged),
                                     ("slide-diff.json", diff_staged), ("page-gold.json", gold_staged)):
                atomic_copy(staged, out / relative)
            atomic_json(out / "evidence-map.json", evidence_map(gold, deck_hash))
            history = {"schema": "academic-ppt-history/1", "entries": entries + [entry], "head_chain_hash": entry["chain_hash"]}
            atomic_json(out / "history.json", history)
            result = load(out / "result.json") if (out / "result.json").is_file() else {}
            result.update({"case_id": frozen["case_id"], "status": "partial", "pipeline_status": "revision committed; independent verification/rendering required",
                           "presentation_path": "presentation.pptx", "editable_presentation": "presentation.pptx",
                           "current_revision": expected_id, "revision": "revision.json", "history": "history.json",
                           "slide_diff": "slide-diff.json", "evidence_map": "evidence-map.json", "page_gold": "page-gold.json",
                           "sources": revision["sources"], "uncertainty": revision["uncertainty"],
                           "operations": copy.deepcopy(revision["operations"]),
                           "applied_operations": copy.deepcopy(tracking["applied_operations"]),
                           "verification": None, "render_report": None, "rendered_pdf": None,
                           "official": official, "scientific_quality": "not assessed by builder"})
            if adaptation is not None:
                result["adaptation"] = copy.deepcopy(adaptation)
            atomic_json(out / "result.json", result)
            if sha(pdf_path) != spec["source_pdf_sha256"] or (base_path.resolve() != (out / "presentation.pptx").resolve() and sha(base_path) != spec["base_deck_sha256"]):
                raise RevisionError("An external source input changed during transaction; do not use this output without investigation.")
            if adaptation is not None:
                for role in ("source_starting_deck", "target_template"):
                    selected = adaptation[role]
                    if sha(selected["path"]) != selected["sha256"]:
                        raise RevisionError("Adaptation %s changed during transaction; investigate before using this output." % role)
            print(json.dumps({"status": "partial", "revision": expected_id, "parent": expected_parent,
                              "restore_version": spec.get("restore_version"), "slides": after_sem["slide_count"],
                              "changed_pages": len(diff["changed_pages"]), "deck_sha256": deck_hash,
                              "out": str(out)}, ensure_ascii=False))
            return revision
    finally:
        doc.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--spec", required=True, type=Path)
    parser.add_argument("--out", required=True, type=Path)
    args = parser.parse_args()
    try:
        revise(args.spec.resolve(), args.out.resolve())
        return 0
    except (RevisionError, json.JSONDecodeError, OSError, zipfile.BadZipFile) as exc:
        print("REVISION REJECTED: " + str(exc), file=sys.stderr)
        return 2
    except Exception as exc:
        print("REVISION FAILED WITHOUT INTENTIONAL SOURCE EDIT: " + str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
