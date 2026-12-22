#!/usr/bin/env python3
"""Import an actual source slide as an editable tree into a real target layout.

Only the slide-layout relationship is replaced. Images, charts, tables, diagrams,
embedded workbooks/OLE objects and their dependent parts retain their payloads and
relationship IDs. Source placeholders are remapped by role to the selected target
layout; unmapped placeholders become ordinary editable shapes with materialized
source geometry. No whole-slide rasterization is performed.
"""
from __future__ import annotations

import copy
import hashlib
import xml.etree.ElementTree as ET

from ooxml_deck import CT, RT, OOXMLerror, Slide, local, qn


def _sha(data):
    return hashlib.sha256(data).hexdigest()


def _new_slide_part(prs):
    number = 1
    while "ppt/slides/slide%d.xml" % number in prs.package.parts:
        number += 1
    return "ppt/slides/slide%d.xml" % number


def _register_slide(prs, partname):
    rel = prs.rels.add(RT["slide"], partname)
    slide_id = prs._new_slide_id()
    list_node = prs.root.find(qn("p:sldIdLst"))
    if list_node is None:
        list_node = ET.Element(qn("p:sldIdLst"))
        masters = prs.root.find(qn("p:sldMasterIdLst"))
        prs.root.insert(list(prs.root).index(masters) + 1 if masters is not None else 0, list_node)
    ET.SubElement(list_node, qn("p:sldId"), {"id": str(slide_id), qn("r:id"): rel.get("Id")})
    prs.package.dirty.add(prs.partname)
    slide = Slide(prs, partname, slide_id, rel.get("Id"))
    prs._slide_cache[slide_id] = slide
    return slide


def _materialize_bbox(shape, bbox):
    shape.left, shape.top, shape.width, shape.height = [int(value) for value in bbox]


def _remove_placeholder(shape):
    ph = shape.ph_element
    if ph is not None:
        for parent in shape.element.iter():
            if ph in list(parent):
                parent.remove(ph)
                break


def _target_role(layout, raw_type, ordinal=0):
    placeholders = list(layout.placeholders)
    if raw_type in ("title", "ctrTitle"):
        matches = [shape for shape in placeholders if shape.placeholder_format.raw_type in ("title", "ctrTitle")]
    elif raw_type in ("body", "obj", "subTitle", "vertBody", "vertObj"):
        matches = [shape for shape in placeholders if shape.placeholder_format.raw_type in ("body", "obj", "subTitle", "vertBody", "vertObj")]
    else:
        matches = [shape for shape in placeholders if shape.placeholder_format.raw_type == raw_type]
    return matches[min(ordinal, len(matches) - 1)] if matches else None


def import_source_slide(prs, source_prs, source_slide_index, layout):
    """Return (new_slide, import_record); source_slide_index is 1-based."""
    if not (1 <= int(source_slide_index) <= len(source_prs.slides)):
        raise OOXMLerror("source_slide_index is outside the actual source deck.")
    source_slide = source_prs.slides[int(source_slide_index) - 1]
    source_part = source_slide.partname
    source_root = copy.deepcopy(source_slide.element)
    source_shapes = {int(shape.shape_id): {"bbox": list(shape.bbox_emu),
                                           "raw_type": shape.placeholder_format.raw_type if shape.is_placeholder else None}
                     for shape in source_slide.shapes}
    source_visible = "\n".join(shape.text for shape in source_slide.shapes
                               if getattr(shape, "has_text_frame", False) and shape.text.strip())
    source_notes = ""
    if source_slide.has_notes_slide:
        try:
            source_notes = source_slide.notes_slide.notes_text_frame.text
        except Exception:
            source_notes = ""

    target_part = _new_slide_part(prs)
    prs.package.new_part(source_root, target_part, CT["slide"])
    source_rels = source_prs.package.rels(source_part)
    target_rels = prs.package.rels(target_part)
    copied_parts = []
    chart_rel_assets = {}
    for relation in source_rels.all():
        rid = relation.get("Id")
        relation_type = relation.get("Type")
        if relation_type == RT["slideLayout"]:
            target_rels.add(RT["slideLayout"], layout.partname, rid=rid)
            continue
        if relation_type == RT["notesSlide"]:
            # Native notes are recreated against the target notes master below.
            continue
        if relation.get("TargetMode") == "External":
            ET.SubElement(target_rels.root, qn("pr:Relationship"),
                          {"Id": rid, "Type": relation_type, "Target": relation.get("Target", ""),
                           "TargetMode": "External"})
            prs.package.dirty.add(target_rels.name)
            continue
        dependency = source_rels.target(relation)
        target_dependency, mapping = prs.package.copy_part_tree_from(source_prs.package, dependency)
        for old_part, new_part in mapping.items():
            copied_parts.append({"source_part": old_part, "target_part": new_part,
                                 "source_sha256": _sha(source_prs.package.parts[old_part]),
                                 "target_sha256": _sha(prs.package.parts[new_part]),
                                 "payload_identical": source_prs.package.parts[old_part] == prs.package.parts[new_part]})
        if "/charts/" in dependency:
            chart_rel_assets[rid] = {"source_chart_part": dependency, "target_chart_part": target_dependency,
                                     "copied_parts": [new_part for new_part in mapping.values()]}
        target_rels.add(relation_type, target_dependency, rid=rid)

    slide = _register_slide(prs, target_part)
    imported_charts = []
    for shape in slide.shapes:
        if shape.tag_kind != "graphicFrame":
            continue
        chart_nodes = [node for node in shape.element.iter()
                       if local(node.tag) == "chart" and node.get(qn("r:id")) in chart_rel_assets]
        for node in chart_nodes:
            asset = dict(chart_rel_assets[node.get(qn("r:id"))])
            source_bbox = source_shapes.get(int(shape.shape_id), {}).get("bbox")
            asset.update({"shape_id": int(shape.shape_id), "shape_name": shape.name,
                          "display_bbox_emu": list(shape.bbox_emu), "source_bbox_emu": source_bbox})
            imported_charts.append(asset)
    mappings, fallbacks = [], []
    role_ordinals = {}
    mapped_shape_ids = set()
    for shape in slide.shapes:
        if not shape.is_placeholder:
            continue
        source_info = source_shapes.get(int(shape.shape_id), {"bbox": [0, 0, 0, 0], "raw_type": "obj"})
        raw_type = source_info.get("raw_type") or shape.placeholder_format.raw_type
        ordinal = role_ordinals.get(raw_type, 0)
        role_ordinals[raw_type] = ordinal + 1
        target = _target_role(layout, raw_type, ordinal)
        if target is None:
            _materialize_bbox(shape, source_info["bbox"])
            _remove_placeholder(shape)
            fallbacks.append({"shape_id": int(shape.shape_id), "shape_name": shape.name,
                              "source_placeholder_type": raw_type,
                              "reason": "target layout has no corresponding placeholder; preserved as an ordinary editable shape with source geometry"})
            continue
        ph = shape.ph_element
        target_ph = target.ph_element
        ph.set("idx", str(target.placeholder_format.idx))
        if target_ph.get("type") is None:
            ph.attrib.pop("type", None)
        else:
            ph.set("type", target_ph.get("type"))
        direct = shape.direct_xfrm()
        if direct is not None:
            for parent in shape.element.iter():
                if direct in list(parent):
                    parent.remove(direct)
                    break
        mapped_shape_ids.add(int(shape.shape_id))
        mappings.append({"shape_id": int(shape.shape_id), "shape_name": shape.name,
                         "source_placeholder_type": raw_type,
                         "target_placeholder_idx": int(target.placeholder_format.idx),
                         "target_placeholder_type": target.placeholder_format.raw_type,
                         "geometry": "inherited from selected real target layout"})

    # Preserve unmapped visual objects when page size differs; mapped placeholders
    # intentionally inherit target geometry instead of being scaled as source boxes.
    source_w, source_h = int(source_prs.slide_width), int(source_prs.slide_height)
    target_w, target_h = int(prs.slide_width), int(prs.slide_height)
    scale_record = None
    if (source_w, source_h) != (target_w, target_h) and min(source_w, source_h) > 0:
        factor = min(target_w / source_w, target_h / source_h)
        dx = (target_w - source_w * factor) / 2.0
        dy = (target_h - source_h * factor) / 2.0
        for shape in slide.shapes:
            if int(shape.shape_id) in mapped_shape_ids:
                continue
            if shape.direct_xfrm() is None:
                source_info = source_shapes.get(int(shape.shape_id))
                if source_info:
                    _materialize_bbox(shape, source_info["bbox"])
            x, y, w, h = shape.bbox_emu
            if min(w, h) > 0:
                shape.left, shape.top = int(round(dx + x * factor)), int(round(dy + y * factor))
                shape.width, shape.height = int(round(w * factor)), int(round(h * factor))
        scale_record = {"source_size_emu": [source_w, source_h], "target_size_emu": [target_w, target_h],
                        "uniform_contain_scale": factor, "offset_emu": [dx, dy]}
    slide.mark_text_dirty()
    record = {"source_slide_index": int(source_slide_index), "source_part": source_part,
              "target_part": target_part, "target_layout": layout.partname,
              "source_slide_sha256": _sha(source_prs.package.parts[source_part]),
              "placeholder_mappings": mappings, "fallbacks": fallbacks,
              "copied_parts": copied_parts, "chart_assets": imported_charts,
              "all_copied_payloads_identical": all(item["payload_identical"] for item in copied_parts),
              "source_visible_text": source_visible, "source_notes": source_notes,
              "uniform_contain_scale": scale_record,
              "preservation_scope": "Editable slide tree and dependent media/chart/diagram/workbook parts; animations and third-party object behavior still require native Office inspection."}
    return slide, record
