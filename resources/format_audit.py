#!/usr/bin/env python3
"""Audit real PPTX template/format constraints using only the standard library.

The integrated verifier calls :func:`audit` after a fresh/existing render result is
available.  The standalone CLI recomputes the same checks and refuses to overwrite
an existing report.  No third-party PowerPoint, PDF, font or imaging package is
used; LibreOffice/Poppler/fontconfig remain external system tools.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import struct
import subprocess
import sys
import zipfile
from datetime import datetime, timezone
from pathlib import Path
import xml.etree.ElementTree as ET

from adaptation_core import path_key as adaptation_path_key, validate_formal_adaptation
from ooxml_deck import NS, Presentation, ShapeCollection, qn
from pdf_tools import run_process, tool_path
from revision_core import dump, load, sha

SCHEMA = "format-audit/1"
PROTECTED_PREFIXES = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/")
STYLE_SUFFIXES = ("bolditalic", "boldoblique", "bold", "italic", "oblique", "regular", "roman")


def resolved_path(base, value):
    if not value:
        return None
    path = Path(str(value)).expanduser()
    return (path if path.is_absolute() else Path(base) / path).resolve()


def new_check(checks, name, required, measured):
    item = {"id": name, "required": required, "measured": measured, "pass": True}
    checks.append(item)
    return item


def fail(check, issues, code, detail):
    check["pass"] = False
    issues.append({"code": code, "check": check["id"], "detail": str(detail), "severity": "failed"})


def normalized_font(value):
    """Normalize only for matching; raw OOXML/PDF names are always retained."""
    value = re.sub(r"^[A-Z]{6}\+", "", str(value or "").strip())
    value = value.replace("_", " ").strip()
    value = re.sub(r"\s*,\s*(bolditalic|bold|italic|oblique|regular)\b", r"-\1", value, flags=re.I)
    value = re.sub(r"\s+", " ", value)
    # Poppler often reports Arial-BoldMT/TimesNewRomanPSMT.  These suffixes are
    # style/encoding decorations, not aliases for metrically compatible fonts.
    value = re.sub(r"(?i)(?:[- ](?:%s))(?:PSMT|PS|MT)?$" % "|".join(STYLE_SUFFIXES), "", value)
    value = re.sub(r"(?i)(?:PSMT|PS|MT)$", "", value)
    return re.sub(r"[^a-z0-9]", "", value.casefold())


def protected_parts(archive):
    return {name: hashlib.sha256(archive.read(name)).hexdigest() for name in archive.namelist()
            if name.startswith(PROTECTED_PREFIXES) and name.endswith(".xml")}


def select_template_base(spec_path, spec, out):
    """Prefer the immutable first revision's real base, not a later current base."""
    first = out / "versions" / "v001.spec.json"
    if first.is_file():
        try:
            candidate = load(first)
            if candidate.get("base_deck"):
                return candidate, first, "versions/v001.spec.json:first_base"
        except (OSError, ValueError):
            pass
    return spec, spec_path, "current_revision_spec:base"


def theme_for_master(master):
    relationships = master.package.rels(master.partname)
    found = [rel for rel in relationships.all() if str(rel.get("Type", "")).endswith("/theme")]
    if len(found) != 1:
        return None
    part = relationships.target(found[0])
    root = master.package.xml(part)
    scheme = root.find(".//a:fontScheme", NS)
    result = {"part": part, "major": {}, "minor": {}, "scripts": []}
    if scheme is not None:
        for role, node_name in (("major", "a:majorFont"), ("minor", "a:minorFont")):
            group = scheme.find(node_name, NS)
            if group is not None:
                for kind in ("latin", "ea"):
                    node = group.find("a:" + kind, NS)
                    result[role][kind] = node.get("typeface") if node is not None else None
                for node in group.findall("a:font", NS):
                    result["scripts"].append({"role": role, "script": node.get("script"),
                                              "typeface": node.get("typeface")})
    return result


def theme_inventory(prs):
    inventory = {}
    for master in prs.slide_masters:
        try:
            inventory[master.partname] = theme_for_master(master)
        except Exception:
            inventory[master.partname] = None
    return inventory


def resolve_typeface(value, theme, title, kind):
    if value:
        shortcuts = {
            "+mj-lt": ("major", "latin"), "+mn-lt": ("minor", "latin"),
            "+mj-ea": ("major", "ea"), "+mn-ea": ("minor", "ea"),
        }
        if value in shortcuts:
            role, font_kind = shortcuts[value]
            return (theme or {}).get(role, {}).get(font_kind), "scheme:" + value
        return value, "actual_run"
    # This is explicitly a fallback observation, not a full paragraph/list-style
    # resolver.  Explicit production font requests write a:latin/a:ea directly.
    role = "major" if title else "minor"
    return (theme or {}).get(role, {}).get(kind), "theme_%s_%s_fallback" % (role, kind)


def placeholder_role(shape):
    if not shape.is_placeholder:
        return None
    raw = shape.placeholder_format.raw_type
    if raw in ("title", "ctrTitle", "vertTitle"):
        return "title"
    if raw in ("body", "obj", "vertBody", "vertObj", "subTitle"):
        return "body"
    return raw


def collect_runs_and_geometry(prs, themes):
    runs, summaries = [], []
    for slide in prs.slides:
        theme = themes.get(slide.slide_layout.master.partname)
        summary = {"slide_index": list(prs.slides).index(slide) + 1, "slide_id": int(slide.slide_id),
                   "layout_partname": slide.slide_layout.partname, "layout_name": slide.slide_layout.name,
                   "title_placeholders": [], "body_placeholders": [], "pictures": []}
        for shape in slide.shapes:
            role = placeholder_role(shape)
            geometry = {"shape_id": int(shape.shape_id), "shape_name": shape.name,
                        "placeholder_type": shape.placeholder_format.raw_type if shape.is_placeholder else None,
                        "bbox_emu": list(shape.bbox_emu)}
            if role == "title":
                summary["title_placeholders"].append(geometry)
            elif role == "body":
                summary["body_placeholders"].append(geometry)
            if not shape.has_text_frame:
                continue
            for paragraph_index, paragraph in enumerate(shape.text_frame.element.findall(qn("a:p")), 1):
                for run_index, element in enumerate(list(paragraph), 1):
                    if element.tag not in (qn("a:r"), qn("a:fld")):
                        continue
                    text_node = element.find(qn("a:t"))
                    text = text_node.text or "" if text_node is not None else ""
                    if not text.strip():
                        continue
                    rpr = element.find(qn("a:rPr"))
                    latin = rpr.find(qn("a:latin")) if rpr is not None else None
                    east_asian = rpr.find(qn("a:ea")) if rpr is not None else None
                    raw_latin = latin.get("typeface") if latin is not None else None
                    raw_ea = east_asian.get("typeface") if east_asian is not None else None
                    effective_latin, latin_basis = resolve_typeface(raw_latin, theme, role == "title", "latin")
                    effective_ea, ea_basis = resolve_typeface(raw_ea, theme, role == "title", "ea")
                    runs.append({"slide_id": int(slide.slide_id), "slide_index": summary["slide_index"],
                                 "shape_id": int(shape.shape_id), "shape_name": shape.name,
                                 "placeholder_role": role, "paragraph_index": paragraph_index,
                                 "run_index": run_index, "text_characters": len(text),
                                 "latin": raw_latin, "ea": raw_ea,
                                 "effective_latin": effective_latin, "effective_ea": effective_ea,
                                 "latin_basis": latin_basis, "ea_basis": ea_basis})
        summaries.append(summary)
    return runs, summaries


def edited_target_keys(revision):
    keys = set()
    for operation in revision.get("changes", {}).get("applied_operations", []):
        kind = operation.get("op")
        slide_id = operation.get("slide_id")
        if kind in ("replace_text", "replace_bullets") and operation.get("shape_id") is not None:
            keys.add((int(slide_id), int(operation["shape_id"])))
        elif kind == "add_slide":
            for field in ("title_shape_id", "body_shape_id"):
                if operation.get(field) is not None:
                    keys.add((int(slide_id), int(operation[field])))
    return keys


def font_requirements(spec, revision):
    font_policy = spec.get("font_policy", revision.get("font_policy", {})) or {}
    format_policy = spec.get("format_policy", revision.get("format_policy", {})) or {}
    found = []

    def add(name, role, source):
        if not isinstance(name, str) or not name.strip():
            return
        found.append({"name": name.strip(), "role": role, "sources": [source]})

    def add_value(value, role, source):
        if isinstance(value, str):
            add(value, role, source)
        elif isinstance(value, (list, tuple)):
            for item in value:
                add_value(item, role, source)

    required = format_policy.get("required_font_families")
    if isinstance(required, dict):
        for key, value in required.items():
            role = "cjk" if key.lower() in ("cjk", "ea", "east_asian") else ("latin" if key.lower() in ("latin", "font_family") else "required")
            add_value(value, role, "format_policy.required_font_families." + key)
    else:
        add_value(required, "required", "format_policy.required_font_families")
    add(font_policy.get("font_family"), "latin", "font_policy.font_family")
    add(font_policy.get("cjk_font_family"), "cjk", "font_policy.cjk_font_family")
    merged = []
    for item in found:
        existing = next((x for x in merged if x["role"] == item["role"] and normalized_font(x["name"]) == normalized_font(item["name"])), None)
        if existing:
            existing["sources"].extend(x["sources"])
        else:
            merged.append(item)
    return merged, font_policy, format_policy


def sfnt_names(path):
    """Read family/full/PostScript names from TTF/OTF/TTC name tables."""
    data = Path(path).read_bytes()
    offsets = [0]
    if data[:4] == b"ttcf" and len(data) >= 12:
        count = struct.unpack(">I", data[8:12])[0]
        if count > 256 or len(data) < 12 + count * 4:
            return set()
        offsets = list(struct.unpack(">%dI" % count, data[12:12 + count * 4]))
    names = set()
    for offset in offsets:
        try:
            if offset + 12 > len(data):
                continue
            count = struct.unpack(">H", data[offset + 4:offset + 6])[0]
            table = None
            for index in range(count):
                start = offset + 12 + index * 16
                tag, _, table_offset, length = struct.unpack(">4sIII", data[start:start + 16])
                if tag == b"name":
                    table = (table_offset, length)
                    break
            if table is None:
                continue
            start, length = table
            _, records, strings = struct.unpack(">HHH", data[start:start + 6])
            for index in range(records):
                pos = start + 6 + index * 12
                platform, _, _, name_id, size, relative = struct.unpack(">HHHHHH", data[pos:pos + 12])
                if name_id not in (1, 4, 6, 16):
                    continue
                raw = data[start + strings + relative:start + strings + relative + size]
                text = raw.decode("utf-16-be" if platform in (0, 3) else "mac_roman", "replace").strip()
                if text:
                    names.add(text)
        except (IndexError, struct.error, ValueError):
            continue
    return names


def system_font_inventory(perform=True):
    result = {"performed": bool(perform), "method": None, "fc_list": shutil.which("fc-list"),
              "fc_match": shutil.which("fc-match"), "files": [], "errors": []}
    names = {}
    if not perform:
        result["availability_note"] = "No explicit font requirement; no system conformity is inferred."
        return result, names, False
    exe = result["fc_list"]
    if exe:
        try:
            proc = run_process([exe, "--format", "%{file}\t%{family}\n"], timeout=45)
            for line in proc.stdout.decode("utf-8", "replace").splitlines():
                if "\t" not in line:
                    continue
                filename, families = line.split("\t", 1)
                for family in families.split(","):
                    family = family.strip()
                    if family:
                        names.setdefault(normalized_font(family), set()).add(family)
                        result["files"].append({"path": filename, "family": family})
            result["method"] = "fc-list"
        except Exception as exc:
            result["errors"].append("fc-list: " + str(exc))
    if result["method"] is None:
        roots = []
        if os.name == "nt":
            roots.append(Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts")
            if os.environ.get("LOCALAPPDATA"):
                roots.append(Path(os.environ["LOCALAPPDATA"]) / "Microsoft" / "Windows" / "Fonts")
        roots += [Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".fonts",
                  Path("/System/Library/Fonts"), Path("/Library/Fonts")]
        seen = set()
        for root in roots:
            if not root.is_dir():
                continue
            for path in root.rglob("*"):
                if path.suffix.lower() not in (".ttf", ".otf", ".ttc") or path in seen:
                    continue
                seen.add(path)
                try:
                    families = sfnt_names(path)
                    for family in families:
                        names.setdefault(normalized_font(family), set()).add(family)
                    result["files"].append({"path": str(path), "families": sorted(families)})
                except (OSError, ValueError) as exc:
                    result["errors"].append(str(path) + ": " + str(exc))
        result["method"] = "stdlib_sfnt_name_table"
    result["discovered_file_records"] = len(result["files"])
    # Do not bloat every report with thousands of host-specific font records.
    result.pop("files", None)
    return result, names, True


def font_match(exe, family):
    if not exe:
        return {"performed": False, "requested": family}
    try:
        proc = run_process([exe, "--format", "%{family}\t%{file}\n", family], timeout=20)
        raw = proc.stdout.decode("utf-8", "replace").strip().splitlines()
        value = raw[0] if raw else ""
        matched, _, filename = value.partition("\t")
        exact = normalized_font(family) in {normalized_font(x) for x in matched.split(",")}
        return {"performed": True, "requested": family, "matched_family": matched or None,
                "matched_file": filename or None, "exact_family_match": exact,
                "fallback_not_satisfaction": not exact}
    except Exception as exc:
        return {"performed": True, "requested": family, "error": str(exc), "fallback_not_satisfaction": True}


def rendered_inventory(out, deck, render_result, slide_count, check, issues):
    measured = check["measured"]
    measured.update({"render_result": "render-result.json" if render_result is not None else None,
                     "available": render_result is not None, "usable": False,
                     "pdffonts": tool_path("pdffonts"), "pages": [], "raw_fonts": []})
    if render_result is None:
        measured["note"] = "Static checks remain measurable; no rendered-font satisfaction is claimed."
        return []
    actual_deck_hash = sha(deck)
    measured["deck_sha256"] = {"required": actual_deck_hash, "render_result": render_result.get("deck_sha256")}
    if render_result.get("deck_sha256") != actual_deck_hash:
        fail(check, issues, "format_render_deck_mismatch", "render-result.json describes different PPTX bytes; its fonts are not evidence for this deck.")
        return []
    pdf = resolved_path(out, render_result.get("pdf"))
    measured["pdf"] = str(pdf) if pdf else None
    if pdf is None or not pdf.is_file():
        measured["pdf_available"] = False
        return []
    measured["pdf_available"] = True
    actual_pdf_hash = sha(pdf)
    measured["pdf_sha256"] = {"required": actual_pdf_hash, "render_result": render_result.get("pdf_sha256")}
    if render_result.get("pdf_sha256") != actual_pdf_hash:
        fail(check, issues, "format_render_pdf_mismatch", "Rendered PDF bytes differ from render-result.json.")
        return []
    measured["usable"] = True
    reported = render_result.get("pages", [])
    actual_pages = []
    if measured["pdffonts"]:
        for page in range(1, slide_count + 1):
            try:
                proc = run_process([measured["pdffonts"], "-f", page, "-l", page, str(pdf)], timeout=45)
                rows = proc.stdout.decode("utf-8", "replace").splitlines()
                fonts = sorted({line.split()[0] for line in rows[2:] if line.split()})
                actual_pages.append({"slide": page, "fonts": fonts, "source": "fresh pdffonts"})
            except Exception as exc:
                measured.setdefault("pdffonts_errors", []).append({"slide": page, "error": str(exc)})
                actual_pages = []
                break
    if not actual_pages:
        for page in range(1, slide_count + 1):
            record = reported[page - 1] if page <= len(reported) else {}
            actual_pages.append({"slide": page, "fonts": sorted(set(record.get("rendered_fonts", []))),
                                 "source": "render-result.json (not independently rerun)"})
    measured["pages"] = actual_pages
    measured["evidence_source"] = "pdffonts" if measured["pdffonts"] and all(x["source"] == "fresh pdffonts" for x in actual_pages) else "render-result"
    measured["raw_fonts"] = sorted({font for page in actual_pages for font in page["fonts"]})
    return actual_pages


def audit_fonts(spec, revision, prs, runs, themes, rendered_pages, render_measured, check, issues):
    requirements, font_policy, format_policy = font_requirements(spec, revision)
    discovery, available, discovery_complete = system_font_inventory(bool(requirements))
    targets = edited_target_keys(revision)
    target_runs = [run for run in runs if (run["slide_id"], run["shape_id"]) in targets]
    theme_values = sorted({value for theme in themes.values() if theme for role in ("major", "minor")
                           for value in theme.get(role, {}).values() if value})
    raw_rendered = sorted({font for page in rendered_pages for font in page["fonts"]})
    rendered_normalized = {normalized_font(font) for font in raw_rendered}
    records = []
    for requirement in requirements:
        name, role = requirement["name"], requirement["role"]
        key = normalized_font(name)
        field = "ea" if role == "cjk" else "latin"
        effective_field = "effective_ea" if role == "cjk" else "effective_latin"
        if role in ("latin", "cjk") and targets:
            scoped = target_runs
            declarations = [{"slide_id": run["slide_id"], "shape_id": run["shape_id"],
                             "raw": run[field], "effective": run[effective_field], "basis": run[field + "_basis"]}
                            for run in scoped]
            declaration_pass = bool(declarations) and all(normalized_font(item["effective"]) == key for item in declarations)
            scope = "current_revision_edited_runs"
        else:
            declarations = [{"slide_id": run["slide_id"], "shape_id": run["shape_id"],
                             "raw": run[field], "effective": run[effective_field], "basis": run[field + "_basis"]}
                            for run in runs if normalized_font(run[effective_field]) == key]
            declaration_pass = bool(declarations) or any(normalized_font(value) == key for value in theme_values)
            scope = "all_actual_runs_and_theme"
        system_names = sorted(available.get(key, set()))
        system_available = bool(system_names) if discovery_complete else None
        match = font_match(discovery.get("fc_match"), name) if requirements else {"performed": False}
        rendered_match = key in rendered_normalized
        record = {**requirement, "normalized_for_matching": key, "declaration_scope": scope,
                  "ooxml_declarations": declarations, "ooxml_requirement_present": declaration_pass,
                  "system_available": system_available, "system_exact_names": system_names,
                  "fc_match": match, "rendered_raw_fonts": raw_rendered,
                  "rendered_match": rendered_match,
                  "rendered_evidence_usable": bool(render_measured.get("usable"))}
        if not declaration_pass:
            fail(check, issues, "font_ooxml_missing", "Required %s font %r is not declared/effectively inherited in scope %s." % (role, name, scope))
        if system_available is not True:
            fail(check, issues, "font_system_unavailable", "Required font %r was not found by exact fc-list/SFNT family discovery; fc-match fallback is not availability." % name)
        if not render_measured.get("usable"):
            fail(check, issues, "font_rendered_evidence_missing", "Required font %r has no usable current render-result/PDF evidence." % name)
        elif not rendered_match:
            fail(check, issues, "font_rendered_missing_or_substituted", "Required font %r is absent from actual rendered fonts %r; fallback/substitution does not pass." % (name, raw_rendered))
        records.append(record)
    check["measured"].update({"policy_explicit": bool(requirements), "requirements": records,
                              "actual_run_count": len(runs), "edited_target_shape_count": len(targets),
                              "actual_runs": runs, "theme_fonts": themes,
                              "system_discovery": discovery,
                              "rendered_evidence": {"usable": render_measured.get("usable"),
                                                    "source": render_measured.get("evidence_source"),
                                                    "raw_fonts": raw_rendered},
                              "none_policy": "font_family=null preserves inheritance and creates no conformance requirement"})
    if not requirements:
        check["measured"]["note"] = "Fonts are recorded only; no Arial or other default family is required."


def srgb_luminance(rgb):
    channels = []
    for value in rgb:
        srgb = value / 255.0
        channels.append(srgb / 12.92 if srgb <= 0.04045 else ((srgb + 0.055) / 1.055) ** 2.4)
    return 0.2126 * channels[0] + 0.7152 * channels[1] + 0.0722 * channels[2]


def contrast_ratio(first, second):
    a, b = srgb_luminance(first), srgb_luminance(second)
    return (max(a, b) + 0.05) / (min(a, b) + 0.05)


def theme_colors(prs):
    records = {}
    for part in sorted(name for name in prs.package.parts if name.startswith("ppt/theme/") and name.endswith(".xml")):
        try:
            root = prs.package.xml(part)
            scheme = root.find(".//a:clrScheme", NS)
            colors = {}
            if scheme is not None:
                for item in list(scheme):
                    token = item.tag.rsplit("}", 1)[-1]
                    srgb = item.find(qn("a:srgbClr"))
                    system = item.find(qn("a:sysClr"))
                    value = srgb.get("val") if srgb is not None else (system.get("lastClr") if system is not None else None)
                    raw = {"kind": "srgbClr" if srgb is not None else ("sysClr" if system is not None else "unmeasured"),
                           "value": value}
                    if system is not None:
                        raw.update({"system_value": system.get("val"), "lastClr": system.get("lastClr")})
                    if value and re.fullmatch(r"[0-9A-Fa-f]{6}", value):
                        raw["rgb"] = [int(value[i:i + 2], 16) for i in (0, 2, 4)]
                        raw["relative_luminance"] = srgb_luminance(raw["rgb"])
                    colors[token] = raw
            records[part] = {"scheme_name": scheme.get("name") if scheme is not None else None, "colors": colors}
        except Exception as exc:
            records[part] = {"error": str(exc), "colors": {}}
    return records


def contrast_pairs(format_policy):
    value = format_policy.get("required_contrast_pairs")
    if value is None:
        return []
    if isinstance(value, dict):
        value = [value]
    elif isinstance(value, (list, tuple)) and len(value) == 2 and all(isinstance(item, str) for item in value):
        value = [value]
    if not isinstance(value, list):
        return [{"invalid": value}]
    pairs = []
    for item in value:
        if isinstance(item, dict):
            pairs.append(item)
        elif isinstance(item, (list, tuple)) and len(item) == 2:
            pairs.append({"text": item[0], "background": item[1]})
        else:
            pairs.append({"invalid": item})
    return pairs


def resolve_color(token, colors):
    if isinstance(token, str) and re.fullmatch(r"#?[0-9A-Fa-f]{6}", token):
        value = token.lstrip("#").upper()
        return {"token": token, "kind": "explicit_srgb", "value": value,
                "rgb": [int(value[i:i + 2], 16) for i in (0, 2, 4)]}
    return colors.get(str(token))


def audit_contrast(format_policy, colors, check, issues):
    pairs = contrast_pairs(format_policy)
    default_minimum = format_policy.get("minimum_contrast_ratio", 4.5)
    try:
        default_minimum = float(default_minimum)
        if default_minimum < 0:
            raise ValueError
    except (TypeError, ValueError):
        fail(check, issues, "theme_contrast_policy", "minimum_contrast_ratio must be a nonnegative number.")
        default_minimum = 4.5
    measurements = []
    for pair in pairs:
        if "invalid" in pair or pair.get("text") is None or pair.get("background") is None:
            fail(check, issues, "theme_contrast_policy", "Each required contrast pair must contain [text, background] or text/background fields: %r" % pair)
            continue
        try:
            minimum = float(pair.get("minimum_contrast_ratio", default_minimum))
        except (TypeError, ValueError):
            fail(check, issues, "theme_contrast_policy", "Invalid pair contrast threshold: %r" % pair)
            continue
        found = []
        for theme, record in colors.items():
            text = resolve_color(pair["text"], record["colors"])
            background = resolve_color(pair["background"], record["colors"])
            item = {"theme": theme, "text_token": pair["text"], "background_token": pair["background"],
                    "text": text, "background": background, "minimum_contrast_ratio": minimum}
            if text and background and text.get("rgb") and background.get("rgb"):
                item["relative_luminance"] = {"text": srgb_luminance(text["rgb"]), "background": srgb_luminance(background["rgb"])}
                item["contrast_ratio"] = contrast_ratio(text["rgb"], background["rgb"])
                item["pass"] = item["contrast_ratio"] + 1e-12 >= minimum
            else:
                item["contrast_ratio"] = None
                item["pass"] = False
            found.append(item)
        if not found:
            fail(check, issues, "theme_color_missing", "No actual a:clrScheme was available for required pair %r." % pair)
        for item in found:
            if not item["pass"]:
                fail(check, issues, "theme_contrast", "Measured contrast for %s/%s in %s is %r, below/unmeasurable for %.6g." %
                     (pair["text"], pair["background"], item["theme"], item["contrast_ratio"], minimum))
        measurements.append({"required": pair, "measured": found, "pass": bool(found) and all(x["pass"] for x in found)})
    check["measured"].update({"policy_explicit": bool(pairs), "theme_colors": colors, "pairs": measurements,
                              "color_space": "WCAG 2.x sRGB relative luminance; sysClr uses actual lastClr",
                              "no_policy_note": None if pairs else "Theme colors are recorded; no all-slide contrast claim is made without required_contrast_pairs."})


def png_dimensions(blob):
    if len(blob) < 33 or not blob.startswith(b"\x89PNG\r\n\x1a\n") or blob[12:16] != b"IHDR":
        raise ValueError("Embedded figure is not a measurable native PNG with IHDR.")
    width, height = struct.unpack(">II", blob[16:24])
    if width < 1 or height < 1:
        raise ValueError("Native PNG dimensions are zero.")
    return width, height


def picture_measurement(slide, shape, evaluated, maximum, binding=None):
    record = {"slide_id": int(slide.slide_id), "shape_id": int(shape.shape_id), "shape_name": shape.name,
              "evaluated_for_policy": bool(evaluated), "display_bbox_emu": list(shape.bbox_emu),
              "rotation_degrees": float(shape.rotation), "srcRect": None}
    try:
        blip = shape.element.find("p:blipFill/a:blip", NS)
        rid = blip.get(qn("r:embed")) if blip is not None else None
        rel = slide.package.rels(slide.partname).get(rid) if rid else None
        if rel is None:
            raise ValueError("Embedded image relationship is missing.")
        part = slide.package.rels(slide.partname).target(rel)
        blob = slide.package.parts[part]
        kind, _ = ShapeCollection._image_kind(blob, part.rsplit(".", 1)[-1] if "." in part else "")
        dimensions = ShapeCollection.image_dimensions(blob, kind)
        if dimensions is not None:
            width, height = dimensions
            measurement_basis = "actual embedded %s header dimensions after real srcRect fractions versus p:spPr/a:xfrm display extent" % kind
        elif isinstance(binding, dict) and isinstance(binding.get("source_aspect_ratio"), (int, float)) and binding["source_aspect_ratio"] > 0:
            width, height = float(binding["source_aspect_ratio"]), 1.0
            measurement_basis = "recorded source display/aspect ratio when the embedded format's dimensions are not decodable with stdlib; honest limitation"
        else:
            raise ValueError("Embedded figure dimensions are not measurable from its real image headers.")
        record.update({"image_part": part, "image_sha256": hashlib.sha256(blob).hexdigest(),
                       "native_png_width": width if kind == "png" else None,
                       "native_png_height": height if kind == "png" else None,
                       "image_kind": kind, "native_width": width, "native_height": height})
        crop = shape.element.find("p:blipFill/a:srcRect", NS)
        fractions = {"l": 0.0, "t": 0.0, "r": 0.0, "b": 0.0}
        if crop is not None:
            raw = {key: crop.get(key) for key in fractions}
            for key in fractions:
                if crop.get(key) is not None:
                    fractions[key] = float(crop.get(key)) / 100000.0
            record["srcRect"] = {"raw_1000th_percent": raw, "fractions": fractions}
        if any(value < 0 for value in fractions.values()) or fractions["l"] + fractions["r"] >= 1 or fractions["t"] + fractions["b"] >= 1:
            raise ValueError("srcRect crop is outside measurable native image bounds.")
        cropped_width = width * (1.0 - fractions["l"] - fractions["r"])
        cropped_height = height * (1.0 - fractions["t"] - fractions["b"])
        _, _, display_width, display_height = shape.bbox_emu
        if min(display_width, display_height) <= 0:
            raise ValueError("Picture display bbox is zero/invalid.")
        record["source_aspect"] = cropped_width / cropped_height
        record["display_aspect"] = display_width / display_height
        record["relative_error"] = abs(record["display_aspect"] - record["source_aspect"]) / record["source_aspect"]
        record["max_relative_error"] = maximum if evaluated else None
        record["pass"] = record["relative_error"] <= maximum + 1e-12 if evaluated else None
        record["measurement"] = measurement_basis
    except Exception as exc:
        record.update({"measurable": False, "error": str(exc), "pass": False if evaluated else None})
    else:
        record["measurable"] = True
    return record


def audit_images(out, prs, format_policy, summaries, check, issues):
    maximum = format_policy.get("max_image_aspect_ratio_error", 0.002)
    try:
        maximum = float(maximum)
        if maximum < 0:
            raise ValueError
    except (TypeError, ValueError):
        fail(check, issues, "image_policy", "max_image_aspect_ratio_error must be a nonnegative number.")
        maximum = 0.002
    check["required"]["max_image_aspect_ratio_error"] = maximum
    gold_path = out / "page-gold.json"
    gold = load(gold_path) if gold_path.is_file() else {"pages": []}
    bindings = {}
    for page in gold.get("pages", []):
        for binding in page.get("figure_evidence", []):
            if binding.get("shape_id") is not None:
                bindings[(int(page.get("slide_id")), int(binding["shape_id"]))] = binding
        for binding in page.get("picture_assets", []):
            if binding.get("shape_id") is not None:
                bindings[(int(page.get("slide_id")), int(binding["shape_id"]))] = binding
    slides = {int(slide.slide_id): slide for slide in prs.slides}
    summary_map = {item["slide_id"]: item for item in summaries}
    records = []
    seen = set()
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.tag_kind != "pic":
                continue
            key = (int(slide.slide_id), int(shape.shape_id))
            evaluated = key in bindings
            record = picture_measurement(slide, shape, evaluated, maximum, bindings.get(key))
            if key in bindings:
                record["figure_evidence"] = {"path": bindings[key].get("path"), "sha256": bindings[key].get("sha256")}
                if "source" in bindings[key]:
                    record["source"] = bindings[key].get("source")
            records.append(record)
            summary_map[int(slide.slide_id)]["pictures"].append(record)
            seen.add(key)
            if evaluated and record.get("pass") is not True:
                if not record.get("measurable"):
                    fail(check, issues, "image_not_measurable", "Evidence-bound picture slide_id %s shape_id %s cannot be measured: %s" %
                         (key[0], key[1], record.get("error")))
                else:
                    fail(check, issues, "image_aspect_ratio", "Evidence-bound picture slide_id %s shape_id %s relative aspect error %.9g exceeds %.9g." %
                         (key[0], key[1], record["relative_error"], maximum))
    for slide_id, shape_id in sorted(set(bindings) - seen):
        fail(check, issues, "figure_picture_missing", "page-gold figure_evidence target slide_id %s shape_id %s is not an actual p:pic." % (slide_id, shape_id))
    check["measured"].update({"page_gold_available": gold_path.is_file(), "figure_evidence_count": len(bindings),
                             "evaluated_picture_count": len(bindings),
                              "pictures": records,
                              "unbound_picture_policy": "All slide p:pic objects are inventoried; only page-gold figure_evidence is failed for aspect distortion by default, so decorative/template images are not condemned without evidence."})
    if not bindings:
        check["measured"]["note"] = "No evidence-bound source figure; no whole-deck image-aspect certification is claimed."


def audit_adaptation(spec_path, spec, revision, base_spec_path, base_spec, base,
                     base_selection, official, checks, issues):
    """Independently recompute adaptation identities and the complete source ledger."""
    spec_has, revision_has = "adaptation" in spec, "adaptation" in revision
    if not spec_has and not revision_has:
        new_check(checks, "adaptation", {"status": "not_requested"},
                  {"status": "not_requested", "note": "No plan/spec/revision adaptation was requested; ordinary revision behavior is unchanged."})
        return
    declared = spec.get("adaptation") if spec_has else revision.get("adaptation")
    declared_source = declared.get("source_starting_deck", {}) if isinstance(declared, dict) else {}
    declared_target = declared.get("target_template", {}) if isinstance(declared, dict) else {}
    if not isinstance(declared_source, dict):
        declared_source = {}
    if not isinstance(declared_target, dict):
        declared_target = {}
    required = {
        "status": "requested",
        "schema": "deck-adaptation/1",
        "source_and_target_actual_sha256_must_match": True,
        "immutable_first_base_must_be_target_template": True,
        "every_real_source_slide_exactly_once_in_map_or_excluded": True,
        "target_indices_in_official_range_and_unique": True,
        "official_target_slide_count": official.get("target_slide_count"),
        "declared_source_sha256": declared_source.get("sha256"),
        "declared_target_sha256": declared_target.get("sha256"),
    }
    measured = {"status": "requested", "base_selection": base_selection,
                "spec_has_adaptation": spec_has, "revision_has_adaptation": revision_has,
                "source_starting_deck": {}, "target_template": {}, "base_target_identity": {}}
    check = new_check(checks, "adaptation", required, measured)
    if not isinstance(declared, dict):
        fail(check, issues, "adaptation_schema", "adaptation must be a resolved object when present; null/self-described scalar values are invalid.")
        return
    if spec_has and revision_has and spec.get("adaptation") != revision.get("adaptation"):
        fail(check, issues, "adaptation_metadata_mismatch", "Current revision-spec adaptation differs from current revision.json adaptation.")

    resolved = {}
    for role in ("source_starting_deck", "target_template"):
        record = declared.get(role, {})
        path = resolved_path(spec_path.parent, record.get("path")) if isinstance(record, dict) else None
        item = {"declared_path": record.get("path") if isinstance(record, dict) else None,
                "resolved_path": str(path) if path else None,
                "declared_sha256": record.get("sha256") if isinstance(record, dict) else None,
                "actual_sha256": None, "exists": bool(path and path.is_file()), "hash_matches": False}
        if path and path.is_file():
            try:
                item["actual_sha256"] = sha(path)
                item["hash_matches"] = item["actual_sha256"] == item["declared_sha256"]
            except Exception as exc:
                item["error"] = str(exc)
        measured[role] = item
        resolved[role] = path
        if not item["hash_matches"]:
            fail(check, issues, "adaptation_" + ("source_hash" if role == "source_starting_deck" else "target_hash"),
                 "%s actual file/SHA-256 does not match the frozen adaptation: %s" % (role, item))

    target_record = declared.get("target_template", {})
    target_path = resolved.get("target_template")
    base_actual_hash = None
    if base and base.is_file():
        try:
            base_actual_hash = sha(base)
        except Exception:
            pass
    base_identity = {
        "base_spec": str(base_spec_path), "base_path": str(base) if base else None,
        "base_spec_sha256": base_spec.get("base_deck_sha256"), "base_actual_sha256": base_actual_hash,
        "target_path": str(target_path) if target_path else None,
        "target_declared_sha256": target_record.get("sha256") if isinstance(target_record, dict) else None,
        "target_actual_sha256": measured["target_template"].get("actual_sha256"),
    }
    base_identity["path_matches_target"] = bool(base and target_path and adaptation_path_key(base) == adaptation_path_key(target_path))
    base_identity["declared_hash_matches_target"] = base_spec.get("base_deck_sha256") == base_identity["target_declared_sha256"]
    base_identity["actual_base_hash_matches_spec"] = base_actual_hash == base_spec.get("base_deck_sha256")
    base_identity["actual_base_hash_matches_actual_target"] = bool(base_actual_hash and base_actual_hash == base_identity["target_actual_sha256"])
    base_identity["pass"] = all(base_identity[key] for key in
                                ("path_matches_target", "declared_hash_matches_target", "actual_base_hash_matches_spec", "actual_base_hash_matches_actual_target"))
    measured["base_target_identity"] = base_identity
    if not base_identity["pass"]:
        fail(check, issues, "adaptation_base_target_identity",
             "The immutable first/original base is not the actual target_template path/hash; old starting-deck masters cannot satisfy adaptation.")

    try:
        recomputed = validate_formal_adaptation(declared, spec_path.parent, official.get("target_slide_count"))
    except Exception as exc:
        measured["recomputation_error"] = str(exc)
        measured["coverage_independently_recomputed"] = False
        fail(check, issues, "adaptation_ledger_recomputation", exc)
    else:
        measured["coverage_independently_recomputed"] = True
        measured["recomputed_source_target_sha256"] = {
            "source_starting_deck": recomputed["source_starting_deck"]["sha256"],
            "target_template": recomputed["target_template"]["sha256"],
        }
        measured["page_map"] = recomputed["page_map"]
        measured["excluded_source_slides"] = recomputed["excluded_source_slides"]
        measured["coverage"] = recomputed["coverage"]
        measured["frozen_value_matches_recomputation"] = recomputed == declared
        if not measured["frozen_value_matches_recomputation"]:
            fail(check, issues, "adaptation_frozen_manifest_mismatch", "Resolved/frozen adaptation differs from fresh real-deck page-ledger recomputation.")


def audit(spec_path, deck, out, output=None, overwrite=False):
    """Return and optionally write a report; standalone writes never overwrite by default."""
    spec_path, deck, out = Path(spec_path).resolve(), Path(deck).resolve(), Path(out).resolve()
    spec = load(spec_path)
    revision = load(out / "revision.json") if (out / "revision.json").is_file() else {}
    render_result = load(out / "render-result.json") if (out / "render-result.json").is_file() else None
    checks, issues = [], []
    prs = Presentation(str(deck))
    themes = theme_inventory(prs)
    runs, summaries = collect_runs_and_geometry(prs, themes)

    base_spec, base_spec_path, selection = select_template_base(spec_path, spec, out)
    base = resolved_path(base_spec_path.parent, base_spec.get("base_deck"))
    signature = new_check(checks, "template_signature",
                          {"original_master_layout_theme_xml_bytes": True,
                           "base_deck_sha256": base_spec.get("base_deck_sha256")},
                          {"base_selection": selection, "base_spec": str(base_spec_path), "base_deck": str(base) if base else None})
    layout_check = new_check(checks, "layout_membership", {"all_current_slide_layouts_belong_to_original_target_package": True}, {})
    size_check = new_check(checks, "slide_constraints", {"size_equals_original_template": True}, {})
    try:
        if base is None or not base.is_file():
            raise ValueError("Original target template/base deck is missing: %s" % base)
        with zipfile.ZipFile(base) as before, zipfile.ZipFile(deck) as current:
            before_parts, current_parts = protected_parts(before), protected_parts(current)
            mismatches = []
            for name, digest in sorted(before_parts.items()):
                actual = current_parts.get(name)
                if actual != digest:
                    mismatches.append({"part": name, "required_sha256": digest, "measured_sha256": actual})
                    fail(signature, issues, "template_signature", "Original master/layout/theme bytes differ: " + name)
            actual_base_hash = sha(base)
            signature["measured"].update({"base_actual_sha256": actual_base_hash,
                                          "base_hash_matches_spec": actual_base_hash == base_spec.get("base_deck_sha256"),
                                          "base_part_sha256": before_parts, "current_part_sha256": current_parts,
                                          "changed_or_missing_parts": mismatches})
            if actual_base_hash != base_spec.get("base_deck_sha256"):
                fail(signature, issues, "template_base_hash", "Original target base no longer equals the first/current frozen spec hash.")
            target_layouts = {name for name in before.namelist() if name.startswith("ppt/slideLayouts/") and name.endswith(".xml")}
            base_root = ET.fromstring(before.read("ppt/presentation.xml"))
            base_size = base_root.find(qn("p:sldSz"))
            base_dimensions = [int(base_size.get("cx")), int(base_size.get("cy"))]
        current_layouts = [slide.slide_layout.partname for slide in prs.slides]
        unknown = sorted({name for name in current_layouts if name not in target_layouts})
        layout_check["measured"].update({"target_layout_parts": sorted(target_layouts), "current_slide_layout_partnames": current_layouts,
                                         "unknown_layouts": unknown})
        for name in unknown:
            fail(layout_check, issues, "layout_membership", "Current slide uses a layout absent from the real target package: " + name)
        official = spec.get("official", revision.get("official", {})) or {}
        current_dimensions = [int(prs.slide_width), int(prs.slide_height)]
        official_size = official.get("slide_size_emu")
        if official_size is None and official.get("slide_width_emu") is not None and official.get("slide_height_emu") is not None:
            official_size = [official["slide_width_emu"], official["slide_height_emu"]]
        expected_count = official.get("target_slide_count")
        size_check["required"].update({"slide_size_emu": official_size or base_dimensions, "target_slide_count": expected_count})
        size_check["measured"].update({"base_slide_size_emu": base_dimensions, "current_slide_size_emu": current_dimensions,
                                       "official_slide_size_emu": official_size, "current_slide_count": len(prs.slides),
                                       "official_target_slide_count": expected_count})
        if current_dimensions != base_dimensions or (official_size is not None and current_dimensions != [int(x) for x in official_size]):
            fail(size_check, issues, "slide_size", "Current slide size differs from original/official fixed canvas.")
        if not isinstance(expected_count, int):
            fail(size_check, issues, "official_slide_count_missing", "official.target_slide_count is required for the format contract.")
        elif len(prs.slides) != expected_count:
            fail(size_check, issues, "slide_count", "Current slide count %d differs from official %d." % (len(prs.slides), expected_count))
    except Exception as exc:
        for check in (signature, layout_check, size_check):
            if check["pass"]:
                fail(check, issues, "template_signature_audit", exc)

    adaptation_official = spec.get("official", revision.get("official", {})) or {}
    audit_adaptation(spec_path, spec, revision, base_spec_path, base_spec, base,
                     selection, adaptation_official, checks, issues)

    font_policy = spec.get("font_policy", revision.get("font_policy", {})) or {}
    format_policy = spec.get("format_policy", revision.get("format_policy", {})) or {}
    uniform = format_policy.get("uniform_title_geometry", True) is not False
    title_check = new_check(checks, "same_layout_title_geometry", {"uniform_title_geometry": uniform},
                            {"title_and_body_positions_recorded": True})
    groups = {}
    for summary in summaries:
        for title in summary["title_placeholders"]:
            groups.setdefault(summary["layout_partname"], []).append({**title, "slide_id": summary["slide_id"], "slide_index": summary["slide_index"]})
    geometry_groups = []
    for layout, titles in sorted(groups.items()):
        boxes = [tuple(title["bbox_emu"]) for title in titles]
        consistent = len(set(boxes)) <= 1
        item = {"layout_partname": layout, "title_count": len(titles), "titles": titles,
                "distinct_bboxes": [list(box) for box in sorted(set(boxes))],
                "applicable": len(titles) > 1, "consistent": consistent if len(titles) > 1 else None}
        geometry_groups.append(item)
        if uniform and len(titles) > 1 and not consistent:
            fail(title_check, issues, "same_layout_title_geometry", "Title placeholder bboxes differ within real layout %s: %s" % (layout, item["distinct_bboxes"]))
    title_check["measured"].update({"layout_groups": geometry_groups,
                                    "total_title_count": sum(item["title_count"] for item in geometry_groups),
                                    "no_title_note": None if geometry_groups else "No title placeholders found; title completeness/consistency is not claimed."})

    render_check = new_check(checks, "render_evidence", {"if_render_result_present_it_must_match_current_deck_and_pdf": True}, {})
    rendered_pages = rendered_inventory(out, deck, render_result, len(prs.slides), render_check, issues)
    for summary in summaries:
        page = rendered_pages[summary["slide_index"] - 1] if summary["slide_index"] <= len(rendered_pages) else {}
        original = (render_result or {}).get("pages", [])
        report_page = original[summary["slide_index"] - 1] if summary["slide_index"] <= len(original) else {}
        summary["rendered_output"] = {"pdf": render_check["measured"].get("pdf"),
                                      "png": report_page.get("png"), "png_sha256": report_page.get("png_sha256"),
                                      "rendered_fonts": page.get("fonts", []), "font_evidence_source": page.get("source"),
                                      "blank": report_page.get("blank")}
    font_check = new_check(checks, "fonts", {"explicit_requirements_only": True,
                                             "system_availability_and_rendered_match_required_when_explicit": True}, {})
    audit_fonts(spec, revision, prs, runs, themes, rendered_pages, render_check["measured"], font_check, issues)

    contrast_check = new_check(checks, "theme_contrast", {"required_contrast_pairs": format_policy.get("required_contrast_pairs"),
                                                          "default_minimum_contrast_ratio": 4.5}, {})
    audit_contrast(format_policy, theme_colors(prs), contrast_check, issues)

    image_check = new_check(checks, "image_aspect_ratio", {"evidence_bound_figures_must_match_native_cropped_aspect": True,
                                                           "max_image_aspect_ratio_error": format_policy.get("max_image_aspect_ratio_error", 0.002)}, {})
    audit_images(out, prs, format_policy, summaries, image_check, issues)

    all_pass = all(item["pass"] is True for item in checks)
    report = {"schema": SCHEMA, "status": "passed" if all_pass else "failed", "all_pass": all_pass,
              "checked_utc": datetime.now(timezone.utc).isoformat(),
              "spec": str(spec_path), "deck": str(deck), "deck_sha256": sha(deck), "out": str(out),
              "format_policy": format_policy, "font_policy": font_policy,
              "checks": checks, "issues": issues, "issue_count": len(issues),
              "output_format_summary": {"slide_count": len(prs.slides),
                                        "slide_size_emu": [int(prs.slide_width), int(prs.slide_height)],
                                        "slides": summaries,
                                        "scope": "Actual per-slide geometry, pictures and render evidence; not an aesthetic or scientific-quality score."},
              "scientific_quality": "not assessed; facts/evidence are neither generated nor rewritten by this audit",
              "official_score": None}
    if output is not None:
        output = Path(output).resolve()
        if output.exists() and not overwrite:
            raise FileExistsError("Refusing to overwrite an existing independent format report: " + str(output))
        dump(output, report)
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--spec", required=True, type=Path, help="OUT/revision-spec.json")
    parser.add_argument("--deck", required=True, type=Path, help="OUT/presentation.pptx")
    parser.add_argument("--out", required=True, type=Path, help="Evidence directory containing page-gold/render-result/revision/history")
    parser.add_argument("--output", required=True, type=Path, help="New independent REPORT.json; an existing file is never overwritten")
    args = parser.parse_args()
    try:
        report = audit(args.spec, args.deck, args.out, args.output, overwrite=False)
        print(json.dumps({"status": report["status"], "all_pass": report["all_pass"],
                          "issue_count": report["issue_count"], "issues": report["issues"][:8],
                          "output": str(args.output.resolve())}, ensure_ascii=False))
        return 0 if report["all_pass"] else 1
    except Exception as exc:
        print("FORMAT AUDIT FAILED TO COMPLETE: " + str(exc), file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
