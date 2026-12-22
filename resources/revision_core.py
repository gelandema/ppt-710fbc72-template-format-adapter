#!/usr/bin/env python3
"""Shared, deterministic primitives for evidence-bound PowerPoint revisions."""
from __future__ import annotations

import hashlib
import json
import math
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from copy import deepcopy
from pathlib import Path

from ooxml_deck import NS, Presentation, qn
from pdf_tools import PDFDocument, valid_bbox as pdf_valid_bbox
from png_tools import image_metrics, read_png

NUMBER = r"[-+]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][-+]?\d+)?"
UNIT = r"(?:%|‰|ppm|ppb|-?fold|times|°[CFK]|(?:[A-Za-zµμΩ°][A-Za-z0-9µμΩ°·*+\-]{0,24})(?:\s*(?:/|\^)\s*[-+]?(?:\d+|[A-Za-z][A-Za-z0-9]*))?)"
MEASURE_RE = re.compile(r"(?<![\w.])(" + NUMBER + r"\s*" + UNIT + r")(?![\w])")
NUMBER_RE = re.compile(r"(?<![\w.])(" + NUMBER + r")(?![\w.])")
NON_TEXT = {"figure", "table", "equation", "schematic", "experimental_data", "image", "chart"}
EVIDENCE_KINDS = {"text", "section", "data"} | NON_TEXT


class RevisionError(ValueError):
    """A safe, user/actionable specification or state rejection."""


def dump(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def load(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def sha_bytes(value):
    return hashlib.sha256(value).hexdigest()


def canonical(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def object_hash(value):
    return sha_bytes(canonical(value).encode("utf-8"))


def title_placeholder_type(value):
    ptype = str(value or "").upper()
    return "TITLE" in ptype and "SUBTITLE" not in ptype


def norm(value):
    text = unicodedata.normalize("NFKC", str(value or "")).replace("\u00ad", "")
    return re.sub(r"\s+", " ", text).strip()


def compact(value):
    return re.sub(r"\s+", "", norm(value))


def resolve(base, value, required=True):
    if not value:
        if required:
            raise RevisionError("A required input path is missing.")
        return None
    path = Path(value)
    path = path if path.is_absolute() else Path(base) / path
    path = path.resolve()
    if required and not path.is_file():
        raise RevisionError("Input does not exist or is not a file: " + str(path))
    return path


def numeric_tokens(text):
    """Return measurements and bare numbers without silently converting either."""
    measures, spans = [], []
    for match in MEASURE_RE.finditer(text):
        token = norm(match.group(1))
        # Ordinary English words following a number are not automatically units.
        # Do not turn figure numbering followed by an English verb/preposition
        # ("Figure 1 retains", "in 2 steps") into a fictitious measurement.
        if re.search(r"\b(?:in|of|from|to|and|or|than|with|without|was|were|is|are|at|on|for|by|as|into|across|between|lower|higher|more|less|compared|via|per|the|a|an|retains?|preserves?|contains?|shows?|showed|reports?|reported|indicates?|demonstrates?|summari[sz]es?|presents?|steps?|conditions?)\b", token, re.I):
            continue
        measures.append(token)
        spans.append(match.span(1))
    numbers = []
    for match in NUMBER_RE.finditer(text):
        if not any(a <= match.start(1) and match.end(1) <= b for a, b in spans):
            numbers.append(match.group(1))
    return measures + numbers


def shape_bbox(shape):
    try:
        return [int(shape.left), int(shape.top), int(shape.width), int(shape.height)]
    except Exception:
        return [0, 0, 0, 0]


FIXED_TEMPLATE_PLACEHOLDERS = {"FOOTER", "SLIDE_NUMBER", "HEADER", "DATE"}
GEOMETRY_COLLISION_EPSILON_EMU = 1270  # Exactly 0.1 pt; ignores only rounding-level edge contact.


def geometry_rect_emu(values, prs):
    """Validate four positive finite inches and return a real in-slide EMU rect."""
    if not isinstance(values, list) or len(values) != 4:
        raise RevisionError("set_shape_geometry rect_in must be [left,top,width,height] in inches.")
    if any(isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(float(value)) or value <= 0
           for value in values):
        raise RevisionError("set_shape_geometry rect_in requires four finite positive numbers; width/height must be greater than zero.")
    rect = [int(round(float(value) * 914400)) for value in values]
    x, y, width, height = rect
    if min(rect) <= 0:
        raise RevisionError("set_shape_geometry rect_in rounds to a zero/nonpositive EMU coordinate or extent.")
    if x + width > int(prs.slide_width) or y + height > int(prs.slide_height):
        raise RevisionError("set_shape_geometry rect_in is outside the actual slide bounds; transaction rejected.")
    return rect


def rect_inches(rect):
    return [int(value) / 914400.0 for value in rect]


def fixed_template_shape(shape):
    if not getattr(shape, "is_placeholder", False):
        return False
    try:
        label = str(shape.placeholder_format.type).upper().split(" (", 1)[0]
    except Exception:
        return False
    return label in FIXED_TEMPLATE_PLACEHOLDERS


def _element_direct_xfrm(element):
    kind = element.tag.rsplit("}", 1)[-1]
    path = {"sp": "p:spPr/a:xfrm", "pic": "p:spPr/a:xfrm", "grpSp": "p:grpSpPr/a:xfrm",
            "graphicFrame": "p:xfrm"}.get(kind)
    return element.find(path, NS) if path else None


def geometry_invariant_xml_sha256(shape):
    """Hash a shape after resolving/materializing xfrm but excluding only off/ext.

    This lets an inherited placeholder gain its necessary local transform without
    hiding changes to text, runs, style, rotation, flips, image references or any
    other target XML.  The original shape_record hash remains unchanged for
    backwards-compatible visible/slide preconditions.
    """
    element = deepcopy(shape._element)
    direct = _element_direct_xfrm(element)
    resolved = shape.resolved_xfrm()
    if resolved is not None:
        replacement = deepcopy(resolved)
        if direct is not None:
            parent = next((parent for parent in element.iter() if direct in list(parent)), None)
            if parent is None:
                raise RevisionError("Cannot locate target xfrm parent for geometry scope audit.")
            parent[list(parent).index(direct)] = replacement
        else:
            kind = element.tag.rsplit("}", 1)[-1]
            if kind in ("sp", "pic"):
                parent = element.find(qn("p:spPr"))
                if parent is None:
                    parent = ET.Element(qn("p:spPr"))
                    tx = element.find(qn("p:txBody"))
                    element.insert(list(element).index(tx) if tx is not None else len(element), parent)
                parent.insert(0, replacement)
            elif kind == "grpSp":
                parent = element.find(qn("p:grpSpPr"))
                if parent is None:
                    raise RevisionError("Group geometry scope audit lacks grpSpPr.")
                parent.insert(0, replacement)
            elif kind == "graphicFrame":
                element.insert(1 if len(element) else 0, replacement)
            else:
                raise RevisionError("Unsupported shape kind for geometry scope audit: " + kind)
        direct = replacement
    if direct is not None:
        for tag in ("a:off", "a:ext"):
            node = direct.find(qn(tag))
            if node is not None:
                direct.remove(node)
    return sha_bytes(ET.tostring(element, encoding="utf-8"))


def shape_record(shape, include_xml=True):
    record = {
        "shape_id": int(shape.shape_id), "name": str(shape.name),
        "shape_type": str(shape.shape_type), "bbox_emu": shape_bbox(shape),
        "rotation": float(getattr(shape, "rotation", 0) or 0),
        "is_placeholder": bool(shape.is_placeholder),
    }
    if shape.is_placeholder:
        try:
            record["placeholder"] = {"idx": int(shape.placeholder_format.idx), "type": str(shape.placeholder_format.type)}
        except Exception:
            pass
    if getattr(shape, "has_text_frame", False):
        record["text"] = shape.text
        record["text_sha256"] = sha_bytes(shape.text.encode("utf-8"))
        paragraphs = []
        for paragraph in shape.text_frame.paragraphs:
            runs = []
            for run in paragraph.runs:
                font = run.font
                runs.append({"text": run.text, "font": font.name,
                             "size_pt": float(font.size.pt) if font.size is not None else None,
                             "bold": font.bold, "italic": font.italic})
            paragraphs.append({"level": paragraph.level, "runs": runs})
        record["paragraphs"] = paragraphs
        try:
            record["auto_size"] = str(shape.text_frame.auto_size)
            record["word_wrap"] = shape.text_frame.word_wrap
        except Exception:
            pass
    if getattr(shape, "shape_type", None) == 13:  # MSO_SHAPE_TYPE.PICTURE
        try:
            record["image_sha256"] = sha_bytes(shape.image.blob)
            record["image_ext"] = shape.image.ext
        except Exception as exc:
            record["image_error"] = str(exc)
    if include_xml:
        # ElementTree covers the stdlib wrapper.  The optional local test
        # fixtures may pass python-pptx/lxml objects back for inspection; their
        # public .xml serialization is used without importing either package.
        try:
            xml_value = getattr(shape._element, "xml", None)
            if isinstance(xml_value, str):
                record["xml_sha256"] = sha_bytes(xml_value.encode("utf-8"))
            else:
                record["xml_sha256"] = sha_bytes(ET.tostring(shape._element, encoding="utf-8"))
        except Exception as exc:
            record["xml_error"] = str(exc)
            record["xml_sha256"] = sha_bytes(repr(shape._element).encode("utf-8"))
    record["position_hash"] = object_hash(record["bbox_emu"])
    # This is the precondition hash printed by inspect_materials.py.
    precondition = {k: record.get(k) for k in ("shape_id", "name", "shape_type", "bbox_emu", "text")}
    record["expected_shape_hash"] = object_hash(precondition)
    return record


def notes_text(slide):
    try:
        return slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
    except Exception:
        return ""


def deck_semantics(prs):
    slides = []
    for index, slide in enumerate(prs.slides, 1):
        shapes = [shape_record(shape) for shape in slide.shapes]
        item = {
            "slide_index": index, "slide_id": int(slide.slide_id),
            "layout_name": slide.slide_layout.name,
            "layout_partname": str(slide.slide_layout.part.partname),
            "shapes": shapes, "notes": notes_text(slide),
        }
        item["visible_hash"] = object_hash({"layout": item["layout_partname"], "shapes": shapes})
        item["core_hash"] = object_hash({"slide_id": item["slide_id"], "visible": item["visible_hash"], "notes": item["notes"]})
        slides.append(item)
    return {
        "slide_width": int(prs.slide_width), "slide_height": int(prs.slide_height),
        "slide_count": len(slides), "slide_order": [s["slide_id"] for s in slides], "slides": slides,
    }


def core_semantics(semantics):
    """Stable academic content/structure used for restore equivalence and diffs."""
    return {"slide_width": semantics["slide_width"], "slide_height": semantics["slide_height"],
            "slide_order": semantics["slide_order"],
            "slides": [{k: s[k] for k in ("slide_id", "layout_partname", "shapes", "notes")} for s in semantics["slides"]]}


def diff_semantics(before, after):
    old = {s["slide_id"]: s for s in before["slides"]}
    new = {s["slide_id"]: s for s in after["slides"]}
    order = list(dict.fromkeys(before["slide_order"] + after["slide_order"]))
    pages = []
    for slide_id in order:
        a, b = old.get(slide_id), new.get(slide_id)
        status = "added" if a is None else "deleted" if b is None else "unchanged"
        moved = bool(a and b and a["slide_index"] != b["slide_index"])
        shape_changes, notes_changed, layout_changed = [], False, False
        if a and b:
            notes_changed = a["notes"] != b["notes"]
            layout_changed = a["layout_partname"] != b["layout_partname"]
            am = {s["shape_id"]: s for s in a["shapes"]}
            bm = {s["shape_id"]: s for s in b["shapes"]}
            for shape_id in list(dict.fromkeys(list(am) + list(bm))):
                x, y = am.get(shape_id), bm.get(shape_id)
                if x == y:
                    continue
                action = "added" if x is None else "deleted" if y is None else "modified"
                shape_changes.append({"shape_id": shape_id, "name": (y or x)["name"], "action": action,
                                      "before": x, "after": y})
            if status == "unchanged" and (shape_changes or notes_changed or layout_changed):
                status = "modified"
        if moved and status == "unchanged":
            status = "moved"
        elif moved and status == "modified":
            status = "modified+moved"
        pages.append({"slide_id": slide_id, "before_index": a["slide_index"] if a else None,
                      "after_index": b["slide_index"] if b else None, "status": status,
                      "before_visible_hash": a["visible_hash"] if a else None,
                      "after_visible_hash": b["visible_hash"] if b else None,
                      "layout_changed": layout_changed, "notes_changed": notes_changed,
                      "shape_changes": shape_changes})
    return {"base_slide_count": before["slide_count"], "current_slide_count": after["slide_count"],
            "base_order": before["slide_order"], "current_order": after["slide_order"], "pages": pages,
            "changed_pages": [p for p in pages if p["status"] != "unchanged"]}


def open_presentation(path):
    try:
        # Presentation performs duplicate/CRC-on-read/path-safety checks and
        # eagerly resolves all real slide/layout/master relationships.
        return Presentation(str(path))
    except Exception as exc:
        if isinstance(exc, RevisionError):
            raise
        raise RevisionError("Damaged or unsupported PPTX/POTX: %s" % exc)


def all_layouts(prs):
    return [layout for master in prs.slide_masters for layout in master.slide_layouts]


def choose_layout(prs, requested):
    layouts = all_layouts(prs)
    if not layouts:
        raise RevisionError("The real template has no slide layouts.")
    if requested is None:
        raise RevisionError("add_slide requires an explicit real layout name or index.")
    if isinstance(requested, int):
        requested = {"index": requested}
    if not isinstance(requested, dict):
        raise RevisionError("layout must be an object or global zero-based index.")
    index, name = requested.get("index"), requested.get("name")
    if index is not None and (not isinstance(index, int) or not 0 <= index < len(layouts)):
        raise RevisionError("Layout index is outside the actual template inventory.")
    if name is not None:
        matches = [x for x in layouts if x.name == name]
        if not matches:
            raise RevisionError("Layout name is absent from the actual template: %s" % name)
        layout = matches[0]
        if index is not None and layouts[index] is not layout:
            raise RevisionError("Layout index and name disagree.")
        return layout
    if index is None:
        raise RevisionError("Layout needs index and/or name.")
    return layouts[index]


def resolve_slide(prs, index):
    if not isinstance(index, int) or not 1 <= index <= len(prs.slides):
        raise RevisionError("slide_index must identify an actual current slide using 1-based indexing: %r" % index)
    return prs.slides[index - 1]


def resolve_shape(slide, target):
    if not isinstance(target, dict) or ("shape_id" not in target and "name" not in target):
        raise RevisionError("A shape target needs shape_id and/or exact name; slide index alone is unsafe.")
    matches = []
    for shape in slide.shapes:
        if "shape_id" in target and int(shape.shape_id) != int(target["shape_id"]):
            continue
        if "name" in target and str(shape.name) != str(target["name"]):
            continue
        matches.append(shape)
    if len(matches) != 1:
        raise RevisionError("Shape target resolved to %d shapes, expected exactly one: %r" % (len(matches), target))
    return matches[0]


def check_shape_precondition(shape, target):
    actual = shape_record(shape)
    if "expected_shape_hash" in target:
        if target["expected_shape_hash"] != actual["expected_shape_hash"]:
            raise RevisionError("Shape precondition hash conflicts with actual original text/position; transaction rejected.")
    else:
        if "expected_text" not in target or "expected_bbox_emu" not in target:
            raise RevisionError("Local text edits require expected_shape_hash, or both expected_text and expected_bbox_emu.")
        if target["expected_text"] != actual.get("text", ""):
            raise RevisionError("Expected original shape text does not match; refusing a blind or wrong-page edit.")
        if [int(x) for x in target["expected_bbox_emu"]] != actual["bbox_emu"]:
            raise RevisionError("Expected original shape position/size does not match.")
    return actual


def check_slide_precondition(slide, operation):
    actual = object_hash([shape_record(s, include_xml=False) for s in slide.shapes])
    if operation.get("expected_slide_hash") != actual:
        raise RevisionError("Slide precondition hash conflicts with actual visible shapes; possible wrong-page edit.")
    return actual


def slide_precondition_hash(slide):
    return object_hash([shape_record(s, include_xml=False) for s in slide.shapes])


def pdf_page_texts(path):
    try:
        doc = PDFDocument(str(path))
        return doc, list(doc.page_texts)
    except Exception as exc:
        if isinstance(exc, RevisionError):
            raise
        raise RevisionError("Cannot open/extract source PDF with system Poppler: %s" % exc)


def valid_bbox(bbox, rect):
    return pdf_valid_bbox(bbox, rect)


def validate_evidence(items, content, doc, page_texts, context, require=True):
    """Validate exact evidence and every visible number/unit against cited pages."""
    scientific = require
    if not isinstance(items, list):
        raise RevisionError(context + ": evidence must be an array.")
    if scientific and not items:
        raise RevisionError(context + ": scientific additions/changes need at least one evidence item.")
    cited_pages, validated = [], []
    for index, item in enumerate(items):
        if not isinstance(item, dict):
            raise RevisionError(context + ": evidence entries must be objects.")
        page, kind, quote = item.get("page"), item.get("kind"), item.get("verbatim_quote")
        if not isinstance(page, int) or not 1 <= page <= len(doc):
            raise RevisionError(context + ": evidence page is invalid.")
        if kind not in EVIDENCE_KINDS:
            raise RevisionError(context + ": unknown evidence kind %r." % kind)
        if not isinstance(quote, str) or not norm(quote) or norm(quote) not in norm(page_texts[page - 1]):
            raise RevisionError(context + ": verbatim_quote is not exact text on source PDF page %s." % page)
        if kind == "section" and not norm(item.get("section")):
            raise RevisionError(context + ": section evidence requires its real section label.")
        if kind in {"figure", "schematic", "experimental_data", "chart", "image"} and not norm(item.get("figure")):
            raise RevisionError(context + ": figure-like evidence requires the real figure number/label.")
        if kind == "table" and not norm(item.get("table")):
            raise RevisionError(context + ": table evidence requires the real table number/label.")
        bbox = item.get("source_bbox")
        if kind in NON_TEXT:
            if not valid_bbox(bbox, doc[page - 1].rect):
                raise RevisionError(context + ": nontext evidence needs a valid PDF-point source_bbox.")
            clipped = doc[page - 1].clipped_text(bbox)
            identity = item.get("figure") or item.get("table") or item.get("section")
            if not norm(identity) or compact(identity) not in compact(clipped) or compact(quote) not in compact(clipped):
                raise RevisionError(context + ": the crop does not contain the declared figure/table number and full quoted caption.")
            # A real small Poppler render rejects blank/degenerate rectangles;
            # no placeholder, fake image metadata, or trust-the-bbox shortcut.
            import tempfile
            with tempfile.TemporaryDirectory(prefix="evidence-crop-audit-") as temp:
                probe = doc[page - 1].render_clip(bbox, 28.8, Path(temp) / "probe.png")
                metrics = probe["png_metrics"]
                if probe["width"] < 2 or probe["height"] < 2 or metrics["degenerate_by_pixels"] or metrics["blank_by_pixels"]:
                    raise RevisionError(context + ": the declared nontext crop is blank or degenerate.")
        record = deepcopy(item)
        record.update({"evidence_index": index, "quote_validated": True,
                       "page_text_sha256": sha_bytes(norm(page_texts[page - 1]).encode("utf-8"))})
        validated.append(record)
        cited_pages.append(page)
    if scientific:
        for token in numeric_tokens(content):
            if not any(norm(token) in norm(page_texts[p - 1]) for p in cited_pages):
                raise RevisionError(context + ": number/unit %r has no exact match on its cited evidence pages; conversion/rounding is forbidden." % token)
    return {"scientific": scientific, "evidence": validated,
            "numeric_unit_locators": [{"value": token, "pages": sorted({p for p in cited_pages if norm(token) in norm(page_texts[p - 1])})}
                                      for token in (numeric_tokens(content) if scientific else [])]}


def structured_notes(value):
    if isinstance(value, str):
        fields = {"transition": value.strip(), "emphasis": "Presenter emphasis supplied in free-form notes.", "supplemental_evidence": "See the slide evidence map."}
        # Free-form notes remain distinct, but the synthetic headings are not evidence.
        return value.strip(), fields
    if not isinstance(value, dict):
        raise RevisionError("Notes must be a string or transition/emphasis/supplemental_evidence object.")
    fields = {}
    for key in ("transition", "emphasis", "supplemental_evidence"):
        if not isinstance(value.get(key), str) or not value[key].strip():
            raise RevisionError("Notes require nonempty " + key + ".")
        fields[key] = value[key].strip()
    text = "TRANSITION\n%s\nEMPHASIS\n%s\nSUPPLEMENTAL EVIDENCE\n%s" % (fields["transition"], fields["emphasis"], fields["supplemental_evidence"])
    return text, fields


def validate_notes_separation(text, visible_text):
    if not norm(text):
        raise RevisionError("Notes cannot be empty when added or replaced.")
    page = compact(visible_text)
    notes = compact(text)
    if page and (notes == page or (len(page) >= 12 and page in notes)):
        raise RevisionError("Presenter notes must add guidance, not copy the visible slide.")
    for line in re.split(r"[\n\r]+", str(text)):
        clean = compact(re.sub(r"^(TRANSITION|EMPHASIS|SUPPLEMENTAL EVIDENCE)\s*", "", line, flags=re.I))
        if len(clean) >= 12 and clean in page:
            raise RevisionError("A notes line duplicates visible slide wording instead of adding presenter guidance.")


def text_width(text, pt):
    total = 0.0
    for char in str(text):
        factor = 1.0 if unicodedata.east_asian_width(char) in "WF" else (.28 if char.isspace() else .56)
        total += factor * pt
    return total


def needed_lines(text, width_pt, pt):
    lines, current = 1, 0.0
    for char in str(text):
        if char == "\n":
            lines, current = lines + 1, 0.0
            continue
        width = text_width(char, pt)
        if current and current + width > width_pt:
            lines, current = lines + 1, width
        else:
            current += width
    return lines


def assert_text_fits(shape, texts, pt, role):
    if min(shape_bbox(shape)[2:]) <= 0:
        raise RevisionError(role + ": target shape has no usable geometry.")
    if not isinstance(texts, list):
        texts = [texts]
    width = max(1.0, (int(shape.width) - 115000) / 12700.0)
    height = max(1.0, (int(shape.height) - 90000) / 12700.0)
    needed = sum(needed_lines(text, width, pt) * pt * 1.42 for text in texts)
    if needed > height:
        raise RevisionError("%s overflows its fixed shape: %.1f pt needed, %.1f pt available; split/reauthor it, never shrink or silently truncate." % (role, needed, height))
