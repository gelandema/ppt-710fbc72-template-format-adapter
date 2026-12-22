#!/usr/bin/env python3
"""Generate synthetic inputs and exercise real CLI transactions/rendering.

No PDF, PPTX or PNG is stored in the Skill. Artifacts are written only beneath --out.
These are interface/safety tests, not scientific-quality or benchmark-score evidence.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import os
import shutil
import stat
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import pymupdf
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches

SKILL = Path(__file__).resolve().parents[1]
RES = SKILL / "resources"
sys.path.insert(0, str(RES))
from revision_core import (core_semantics, deck_semantics, dump, load, object_hash, open_presentation, sha, shape_record,
                           slide_precondition_hash)
from revise_deck import protected_parts, set_shape_text


def command(script, *args, cwd=None):
    env = os.environ.copy()
    blocker = SKILL / "tests" / "import_block"
    env["PYTHONPATH"] = str(blocker) + (os.pathsep + env["PYTHONPATH"] if env.get("PYTHONPATH") else "")
    env["PYTHONNOUSERSITE"] = "1"
    proc = subprocess.run([sys.executable, str(script), *map(str, args)], cwd=str(cwd or SKILL), env=env,
                          stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                          encoding="utf-8", errors="replace", timeout=240)
    return {"returncode": proc.returncode, "stdout": proc.stdout, "stderr": proc.stderr}


def writable(path):
    path.chmod(stat.S_IWRITE | stat.S_IREAD)


def mutable_copytree(source, destination):
    if destination.exists():
        shutil.rmtree(destination)
    shutil.copytree(source, destination)
    for path in destination.rglob("*"):
        if path.is_file():
            writable(path)


def make_pdf(path):
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    page.insert_text((60, 65), "Synthetic Catalysis Study", fontsize=22)
    page.insert_text((60, 110), "Abstract", fontsize=14)
    page.insert_text((60, 150), "The catalyst reached 80 ms under the reference protocol.", fontsize=11)
    page.insert_text((60, 185), "This document is generated at test time and is not a formal case answer.", fontsize=10)
    page = doc.new_page(width=612, height=792)
    page.insert_text((60, 60), "Results", fontsize=18)
    page.insert_text((60, 90), "The response was 80 ms with a 2.5 °C increase.", fontsize=11)
    page.draw_rect(pymupdf.Rect(80, 130, 520, 330), color=(.15, .25, .4), width=1.2)
    page.draw_line((110, 300), (490, 300), color=(.2, .2, .2), width=1)
    page.draw_line((110, 300), (110, 155), color=(.2, .2, .2), width=1)
    points = [(125, 282), (185, 260), (245, 225), (305, 238), (365, 185), (455, 170)]
    for a, b in zip(points, points[1:]):
        page.draw_line(a, b, color=(.05, .35, .7), width=2)
    for point in points:
        page.draw_circle(point, 4, color=(.8, .2, .1), fill=(.8, .2, .1))
    page.insert_text((85, 350), "Time (s)", fontsize=9)
    page.insert_text((60, 385), "Figure 1. Synthetic response at 80 ms; values are illustrative test data.", fontsize=9)
    page = doc.new_page(width=612, height=792)
    page.insert_text((60, 65), "Limitations", fontsize=18)
    page.insert_text((60, 110), "The estimate is limited to one synthetic condition; uncertainty remains 5%.", fontsize=11)
    page.insert_text((60, 150), "No external scientific conclusion is implied by this interface fixture.", fontsize=10)
    doc.save(path)
    doc.close()


def make_template(path):
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "Synthetic real master/layout template"
    prs.core_properties.subject = "Runtime-generated interface fixture"
    prs.save(path)


def starting_deck(template, path):
    prs = Presentation(str(template))
    layout = list(prs.slide_masters)[0].slide_layouts[1]
    titles = ["Synthetic study", "Starting response", "Limitations"]
    bodies = ["The reference protocol reports 80 ms.", "The reported response is 80 ms.", "Generalization remains unresolved."]
    for index in range(3):
        slide = prs.slides.add_slide(layout)
        slide.shapes.title.text_frame.clear()
        body = next(s for s in slide.placeholders if s != slide.shapes.title and hasattr(s, "text_frame"))
        body.left, body.top, body.width, body.height = Inches(.65), Inches(1.55), Inches(5.6), Inches(4.7)
        set_shape_text(slide.shapes.title, titles[index], None, {"font_family": "Arial", "title_pt": 30, "body_pt": 20}, "title")
        set_shape_text(body, "", [bodies[index]], {"font_family": "Arial", "title_pt": 30, "body_pt": 20}, "body")
        slide.notes_slide.notes_text_frame.text = "TRANSITION\nIntroduce this synthetic slide.\nEMPHASIS\nQualify the fixture aloud.\nSUPPLEMENTAL EVIDENCE\nUse the accompanying source page."
    prs.save(path)


def body_only_deck(template, path):
    """Fixture with a real body-only layout and master-inherited body geometry."""
    intermediate = path.with_suffix(".layout.pptx")
    ns = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
    with zipfile.ZipFile(template) as source, zipfile.ZipFile(intermediate, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename == "ppt/slideLayouts/slideLayout2.xml":
                root = ET.fromstring(data)
                tree = root.find("p:cSld/p:spTree", ns)
                for shape in list(tree):
                    ph = shape.find("p:nvSpPr/p:nvPr/p:ph", ns)
                    if ph is not None and ph.get("type") == "title":
                        tree.remove(shape)
                data = b"<?xml version='1.0' encoding='UTF-8' standalone='yes'?>\n" + ET.tostring(root, encoding="utf-8")
            target.writestr(info, data)
    prs = Presentation(str(intermediate))
    slide = prs.slides.add_slide(prs.slide_masters[0].slide_layouts[1])
    assert slide.shapes.title is None
    body = next(s for s in slide.placeholders if "BODY" in str(s.placeholder_format.type) or "OBJECT" in str(s.placeholder_format.type))
    set_shape_text(body, "", ["The reference protocol reports 80 ms."], {"font_family": "Arial", "title_pt": 30, "body_pt": 20}, "body")
    assert not slide.has_notes_slide
    prs.save(path)
    intermediate.unlink()


FIGURE_EVIDENCE = {"page": 2, "kind": "figure", "section": "Results", "figure": "Figure 1",
                   "verbatim_quote": "Figure 1. Synthetic response at 80 ms; values are illustrative test data.",
                   "source_bbox": [50, 115, 550, 405]}
TEXT80 = {"page": 2, "kind": "data", "section": "Results",
          "verbatim_quote": "The response was 80 ms with a 2.5 °C increase."}
ABSTRACT = {"page": 1, "kind": "data", "section": "Abstract",
            "verbatim_quote": "The catalyst reached 80 ms under the reference protocol."}
LIMIT = {"page": 3, "kind": "section", "section": "Limitations",
         "verbatim_quote": "The estimate is limited to one synthetic condition; uncertainty remains 5%."}
NOTES1 = {"transition": "Move from the protocol into the observed response.",
          "emphasis": "Distinguish this interface fixture from a real experiment.",
          "supplemental_evidence": "Point to the source sentence when answering questions."}
NOTES2 = {"transition": "Keep the response trace connected to the protocol.",
          "emphasis": "Keep the complete source caption visible while explaining the trace.",
          "supplemental_evidence": "Use the retained crop for questions about identity and units."}
NOTES3 = {"transition": "Close by qualifying rather than extending the result.",
          "emphasis": "Do not generalize beyond the single fixture condition.",
          "supplemental_evidence": "Return to the limitations sentence for scope questions."}


def official():
    return {"audience": "synthetic technical reviewers", "language": "English", "time_minutes": 9, "target_slide_count": 3}


def base_fields(root, out, revision_id, parent, base=None):
    base = Path(base or out / "presentation.pptx")
    return {"id": revision_id, "parent": parent, "reason": "Agent-directed synthetic revision",
            "case_id": "synthetic-evidence-revision", "base_deck": str(base), "base_deck_sha256": sha(base),
            "source_pdf": str(root / "source.pdf"), "source_pdf_sha256": sha(root / "source.pdf"),
            "uncertainty": ["Synthetic data tests software contracts only."]}


def add_slide(at, title, claim, bullets, evidence, notes, figure=False):
    return {"op": "add_slide", "at_index": at, "layout": {"index": 1, "name": "Title and Content"},
            "title": title, "claim": claim, "bullets": bullets, "scientific": True, "evidence": [evidence],
            "notes": notes, "body_rect_in": [.65, 1.65, 8.7, 1.2]}


def generate_v1(root, out):
    spec = base_fields(root, out, "v001", None, root / "template.pptx")
    spec.update({"official": official(), "font_policy": {"font_family": "Arial", "title_pt": 30, "body_pt": 20, "caption_pt": 18},
                 "allowed_regions": [{"slide_index": 2, "name": "source-figure", "rect_in": [.65, 3.0, 8.7, 4.1]}],
                 "operations": [
                     add_slide(1, "Synthetic study", "A controlled fixture anchors a measured response.", ["The reference protocol reports 80 ms."], ABSTRACT, NOTES1),
                     add_slide(2, "Response at 80 ms", "The synthetic response is reported on the source page.", ["Figure 1 retains its number and full caption.", "The reported response is 80 ms."], TEXT80, NOTES2),
                     add_slide(3, "Limitations", "The result is limited to one synthetic condition.", ["Generalization remains unresolved."], LIMIT, NOTES3)]})
    path = root / "spec-v001.json"
    dump(path, spec)
    return path


def target_shape(deck, slide_index, body=True):
    prs = Presentation(str(deck))
    slide = prs.slides[slide_index - 1]
    shape = next(s for s in slide.shapes if getattr(s, "has_text_frame", False) and (("TITLE" not in str(s.placeholder_format.type)) if body and s.is_placeholder else True)) if body else slide.shapes.title
    return {"shape_id": shape.shape_id, "name": shape.name, "expected_shape_hash": shape_record(shape)["expected_shape_hash"]}


def generate_v2(root, out):
    prs = Presentation(str(out / "presentation.pptx"))
    slide = prs.slides[1]
    slide_hash = slide_precondition_hash(slide)
    target = target_shape(out / "presentation.pptx", 2)
    spec = base_fields(root, out, "v002", "v001")
    spec.update({"reason": "Local evidence update on slide 2 only, plus source figure and distinct notes",
                 "allowed_regions": [{"slide_index": 2, "name": "source-figure", "rect_in": [.65, 3.0, 8.7, 4.1]}],
                 "operations": [
                     {"op": "set_notes", "slide_index": 2, "expected_slide_hash": slide_hash, "scientific": False, "evidence": [],
                      "notes": {"transition": "Use the retained visual to move from protocol to evidence.",
                                "emphasis": "Explain the measured qualifiers before discussing interpretation.",
                                "supplemental_evidence": "Refer to the complete source caption during questions."}},
                     {"op": "insert_figure", "slide_index": 2, "expected_slide_hash": slide_hash, "region": "source-figure",
                      "evidence": FIGURE_EVIDENCE, "pdf_bbox": FIGURE_EVIDENCE["source_bbox"]},
                     {"op": "replace_bullets", "slide_index": 2, "target": target, "scientific": True, "evidence": [TEXT80],
                      "claim": "The measured fixture response and temperature rise remain source-bound.",
                      "bullets": ["Figure 1 retains its original complete caption.", "The observation is 80 ms with a 2.5 °C increase."]}]})
    path = root / "spec-v002.json"
    dump(path, spec)
    return path


def generate_v3(root, out):
    prs = Presentation(str(out / "presentation.pptx"))
    slide_hash = slide_precondition_hash(prs.slides[2])
    target = target_shape(out / "presentation.pptx", 3)
    spec = base_fields(root, out, "v003", "v002")
    spec.update({"reason": "Second local round updates only the limitation explanation",
                 "operations": [{"op": "set_notes", "slide_index": 3, "expected_slide_hash": slide_hash, "scientific": True, "evidence": [LIMIT],
                                 "notes": {"transition": "End by separating evidence from unresolved generalization.",
                                           "emphasis": "State the remaining 5% uncertainty without converting or rounding it.",
                                           "supplemental_evidence": "Keep the original limitations sentence available for review."}},
                                {"op": "replace_bullets", "slide_index": 3, "target": target, "scientific": True, "evidence": [LIMIT],
                                 "claim": "The fixture result remains explicitly bounded.", "bullets": ["Uncertainty remains 5% in this synthetic condition."]}]})
    path = root / "spec-v003.json"
    dump(path, spec)
    return path


def generate_restore(root, out):
    spec = base_fields(root, out, "v004", "v003")
    spec.update({"reason": "Restore v001 semantics after reviewing two later local rounds; preserve all history",
                 "restore_version": "v001", "operations": []})
    path = root / "spec-v004-restore.json"
    dump(path, spec)
    return path


def revise(root, spec, out, expected=0):
    result = command(RES / "revise_deck.py", "--spec", spec, "--out", out, cwd=root)
    if result["returncode"] != expected:
        raise AssertionError("revise exit %s != %s\n%s\n%s" % (result["returncode"], expected, result["stdout"], result["stderr"]))
    return result


def verify(root, out, expected=0, mode="fresh"):
    result = command(RES / "verify_revision.py", "--spec", out / "revision-spec.json", "--deck", out / "presentation.pptx",
                     "--out", out, "--render-mode", mode, cwd=root)
    if result["returncode"] != expected:
        raise AssertionError("verify exit %s != %s\n%s\n%s" % (result["returncode"], expected, result["stdout"], result["stderr"]))
    return result


def assert_rejection(results, name, root, out, spec, codes=None, output_exists=True):
    before = {str(p.relative_to(out)): sha(p) for p in out.rglob("*") if p.is_file()} if output_exists and out.exists() else {}
    response = revise(root, spec, out, expected=2)
    after = {str(p.relative_to(out)): sha(p) for p in out.rglob("*") if p.is_file()} if output_exists and out.exists() else {}
    if before != after:
        raise AssertionError(name + ": rejected transaction changed delivered files")
    results.append({"name": name, "kind": "negative_revision_rejection", "passed": True, "stderr": response["stderr"].strip(),
                    "required_code_found": not codes or any(code in response["stderr"] for code in (codes or []))})
    if codes and not any(code in response["stderr"] for code in codes):
        raise AssertionError(name + ": rejection did not identify expected condition: " + response["stderr"])


def fresh_negative_spec(root, out, name, operations, allowed_regions=None):
    entries = load(out / "history.json")["entries"]
    number = len(entries) + 1
    spec = base_fields(root, out, "v%03d" % number, entries[-1]["id"])
    spec["reason"] = name
    spec["operations"] = operations
    if allowed_regions is not None:
        spec["allowed_regions"] = allowed_regions
    path = root / "negative-specs" / (name + ".json")
    dump(path, spec)
    return path


def verify_negative(results, name, root, out, expected_codes):
    response = command(RES / "verify_revision.py", "--spec", out / "revision-spec.json", "--deck", out / "presentation.pptx",
                       "--out", out, "--render-mode", "audit-existing", cwd=root)
    if response["returncode"] != 1:
        raise AssertionError(name + ": verifier did not fail\n" + response["stdout"] + response["stderr"])
    verification = load(out / "verification.json")
    codes = {item["code"] for item in verification["issues"]}
    if not set(expected_codes) & codes:
        raise AssertionError(name + ": expected %s, got %s" % (expected_codes, sorted(codes)))
    results.append({"name": name, "kind": "negative_independent_verification", "passed": True,
                    "expected_codes_observed": sorted(set(expected_codes) & codes), "all_codes": sorted(codes)})


def alter_zip_part(deck, prefix):
    temp = deck.with_suffix(".rewrite.pptx")
    with zipfile.ZipFile(deck) as source, zipfile.ZipFile(temp, "w", zipfile.ZIP_DEFLATED) as target:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename.startswith(prefix) and info.filename.endswith(".xml"):
                data = data.replace(b"</", b"<!-- synthetic template tamper --></", 1) if b"</" in data else data + b"<!-- tamper -->"
            target.writestr(info, data)
    temp.replace(deck)


def run(out):
    out.mkdir(parents=True, exist_ok=True)
    os.environ["ACADEMIC_PPT_TEST_BLOCK_LOG"] = str(out / "runtime-import-block.jsonl")
    root = out / "synthetic-inputs"
    root.mkdir(exist_ok=True)
    make_pdf(root / "source.pdf")
    make_template(root / "template.pptx")
    starting_deck(root / "template.pptx", root / "starting-deck.pptx")
    body_only_deck(root / "template.pptx", root / "body-only-deck.pptx")
    case = {"case_id": "synthetic-evidence-revision",
            "source_pdf": "source.pdf", "template": "template.pptx", "starting_deck": "starting-deck.pptx",
            "output_contract": ["presentation_path", "evidence_map", "history", "slide_diff", "verification", "rendered_pdf"]}
    dump(root / "case.json", case)
    (root / "task.md").write_text("Synthetic only: exactly 3 slides, English, 9 minutes, synthetic technical reviewers. Edit the actual template/start deck; never change official constraints.\n", encoding="utf-8")
    results = []
    guard = command(SKILL / "tests" / "import_guard.py", "--resources", RES, "--json", out / "import-guard.json", cwd=root)
    if guard["returncode"] != 0:
        raise AssertionError("AST stdlib/local import guard failed: " + str(guard))
    blocked_probe = command("-c", "import pptx", cwd=root)
    if blocked_probe["returncode"] == 0 or "TEST IMPORT BLOCK" not in blocked_probe["stderr"]:
        raise AssertionError("Third-party import blocking was not active: " + str(blocked_probe))
    results.append({"name": "AST stdlib/local import guard + active third-party poison", "kind": "positive", "passed": True,
                    "guarded_files": load(out / "import-guard.json")["file_count"]})
    inspected = command(RES / "inspect_materials.py", "--case", root / "case.json", "--task", root / "task.md", "--out", out / "inventory", cwd=root)
    if inspected["returncode"] != 0:
        raise AssertionError(inspected)
    deck_inventory = load(out / "inventory" / "deck-inventory.json")
    inventoried_start = next(p for p in deck_inventory["presentations"] if p["slide_count"] == 3)
    assert inventoried_start["starting_slides"][0]["shapes"][0]["expected_shape_hash"]
    source_pages = load(out / "inventory" / "source-pages.json")
    assert len(source_pages["pdfs"][0]["pages"]) == 3 and source_pages["pdfs"][0]["pages"][1]["caption_candidates"]
    results.append({"name": "actual case/task/PDF/PPTX inspection", "kind": "positive", "passed": True})

    main = out / "main"
    template_hash = sha(root / "template.pptx")
    revise(root, generate_v1(root, main), main)
    v1_sem = deck_semantics(Presentation(str(main / "presentation.pptx")))
    v1_hash = sha(main / "presentation.pptx")
    verify(root, main)
    assert sha(root / "template.pptx") == template_hash
    assert len(v1_sem["slides"]) == 3
    shutil.copyfile(main / "rendered" / "slide-002.png", out / "v1-slide-002.png")
    results.append({"name": "real template generation, notes, fresh LO PDF/PNGs", "kind": "positive", "passed": True,
                    "artifact": str(main / "versions" / "v001.pptx")})

    revise(root, generate_v2(root, main), main)
    v2_sem = deck_semantics(Presentation(str(main / "presentation.pptx")))
    v2_hash = sha(main / "presentation.pptx")
    verify(root, main)
    diff = load(main / "slide-diff.json")
    assert [p["slide_id"] for p in diff["changed_pages"]] == [v1_sem["slide_order"][1]]
    for index in (0, 2):
        before = next(s for s in v1_sem["slides"] if s["slide_id"] == v1_sem["slide_order"][index])
        after = next(s for s in v2_sem["slides"] if s["slide_id"] == before["slide_id"])
        assert before["core_hash"] == after["core_hash"]
    assert any(s["name"].startswith("Source clip: Figure 1") for s in v2_sem["slides"][1]["shapes"])
    assert v2_sem["slides"][1]["notes"] != "\n".join(s.get("text", "") for s in v2_sem["slides"][1]["shapes"])
    shutil.copyfile(main / "rendered" / "slide-002.png", out / "v2-slide-002.png")
    mutable_copytree(main, out / "verified-v2-control")
    results.append({"name": "one-page local edit + true Figure 1 clip + non-target semantic identity", "kind": "positive", "passed": True,
                    "artifact": str(main / "versions" / "v002.pptx")})

    revise(root, generate_v3(root, main), main)
    v3_sem = deck_semantics(Presentation(str(main / "presentation.pptx")))
    v3_hash = sha(main / "presentation.pptx")
    verify(root, main)
    diff3 = load(main / "slide-diff.json")
    assert [p["slide_id"] for p in diff3["changed_pages"]] == [v2_sem["slide_order"][2]]
    shutil.copyfile(main / "rendered" / "slide-003.png", out / "v3-slide-003.png")
    results.append({"name": "second independent round, diff and linked history", "kind": "positive", "passed": True,
                    "artifact": str(main / "versions" / "v003.pptx")})

    revise(root, generate_restore(root, main), main)
    restored_sem = deck_semantics(Presentation(str(main / "presentation.pptx")))
    assert object_hash(core_semantics(restored_sem)) == object_hash(core_semantics(v1_sem))
    assert sha(main / "versions" / "v001.pptx") == v1_hash
    assert sha(main / "versions" / "v002.pptx") == v2_hash and sha(main / "versions" / "v003.pptx") == v3_hash
    assert load(main / "history.json")["entries"][-1]["restore_version"] == "v001"
    verify(root, main)
    shutil.copyfile(main / "rendered" / "slide-002.png", out / "rollback-v4-slide-002.png")
    results.append({"name": "restore v001 as new v004; old snapshots immutable", "kind": "positive", "passed": True,
                    "artifact": str(main / "versions" / "v004.pptx")})

    # Actual starting-deck copy edit: one shape changes, every other slide is semantically identical.
    start_out = out / "starting-deck-edit"
    spec = base_fields(root, start_out, "v001", None, root / "starting-deck.pptx")
    spec["official"] = official()
    start_deck = root / "starting-deck.pptx"
    spec["operations"] = []
    # Evidence-only binding must not create a fake visible diff on existing slides.
    for slide_index in (1, 2, 3):
        spec["operations"].append({"op": "bind_evidence", "slide_index": slide_index, "target": target_shape(start_deck, slide_index, body=False),
                                   "scientific": False, "evidence": []})
    for slide_index, evidence in ((1, ABSTRACT), (3, LIMIT)):
        spec["operations"].append({"op": "bind_evidence", "slide_index": slide_index, "target": target_shape(start_deck, slide_index),
                                   "scientific": True, "evidence": [evidence]})
    spec["operations"].append({"op": "replace_bullets", "slide_index": 2, "target": target_shape(start_deck, 2),
                                "scientific": True, "evidence": [TEXT80], "bullets": ["The observation is 80 ms with a 2.5 °C increase."]})
    start_spec = root / "spec-starting-deck.json"
    dump(start_spec, spec)
    start_hash = sha(root / "starting-deck.pptx")
    revise(root, start_spec, start_out)
    start_diff = load(start_out / "slide-diff.json")
    assert len(start_diff["changed_pages"]) == 1 and sha(root / "starting-deck.pptx") == start_hash
    verify(root, start_out)
    assert len(load(start_out / "page-gold.json")["pages"][0]["shape_evidence"]) == 2
    results.append({"name": "real starting-deck copy: evidence-only binding + one stable edit + LO verification", "kind": "positive", "passed": True,
                    "artifact": str(start_out / "presentation.pptx")})

    # Boundary fixture: source slide/layout has no title placeholder, body has no
    # direct xfrm (inherits real master), and notesSlide/notesMaster are absent.
    body_base = root / "body-only-deck.pptx"
    body_prs = Presentation(str(body_base))
    assert body_prs.slides[0].shapes.title is None and not body_prs.slides[0].has_notes_slide
    body_target = target_shape(body_base, 1)
    body_slide_hash = slide_precondition_hash(body_prs.slides[0])
    body_out = out / "body-only-edit"
    body_spec = base_fields(root, body_out, "v001", None, body_base)
    body_spec["official"] = dict(official(), target_slide_count=1)
    body_spec["operations"] = [
        {"op": "set_notes", "slide_index": 1, "expected_slide_hash": body_slide_hash,
         "scientific": False, "evidence": [], "notes": "Explain the body-only evidence layout without inventing a title."},
        {"op": "replace_bullets", "slide_index": 1, "target": body_target, "scientific": True,
         "evidence": [ABSTRACT], "bullets": ["The reference protocol reports 80 ms in this body-only page."]}]
    body_path = root / "spec-body-only.json"
    dump(body_path, body_spec)
    before_notes_parts = set(zipfile.ZipFile(body_base).namelist())
    assert not any(x.startswith("ppt/notesSlides/") or x.startswith("ppt/notesMasters/") for x in before_notes_parts)
    original_protected = protected_parts(body_base)
    revise(root, body_path, body_out)
    body_sem = deck_semantics(open_presentation(body_out / "presentation.pptx"))
    assert body_sem["slide_count"] == 1 and body_sem["slides"][0]["notes"].startswith("Explain the body-only")
    assert not any("TITLE" in shape.get("placeholder", {}).get("type", "") for shape in body_sem["slides"][0]["shapes"])
    assert body_sem["slides"][0]["shapes"][0]["bbox_emu"][2] > 0
    after_notes_names = set(zipfile.ZipFile(body_out / "presentation.pptx").namelist())
    assert any(x.startswith("ppt/notesSlides/notesSlide") for x in after_notes_names)
    after_protected = protected_parts(body_out / "presentation.pptx")
    assert all(after_protected.get(name) == digest for name, digest in original_protected.items())
    verify(root, body_out)
    results.append({"name": "body-only real layout + inherited geometry + newly created legal notes", "kind": "positive", "passed": True,
                    "artifact": str(body_out / "presentation.pptx")})

    # Explicit structural operations: delete one named page, add one real-layout
    # page, then move an expected original page; no automatic deck-wide reorder.
    structural_out = out / "structural-edit"
    structural_base = main / "presentation.pptx"
    structural_prs = Presentation(str(structural_base))
    deleted_id = int(structural_prs.slides[1].slide_id)
    moved_id = int(structural_prs.slides[2].slide_id)
    deleted_hash = slide_precondition_hash(structural_prs.slides[1])
    moved_hash = slide_precondition_hash(structural_prs.slides[2])
    structural_spec = base_fields(root, structural_out, "v001", None, structural_base)
    structural_spec["official"] = official()
    structural_spec["operations"] = [
        {"op": "delete_slide", "slide_index": 2, "expected_slide_hash": deleted_hash},
        add_slide(2, "Replacement evidence", "A newly authored page remains source-bound.", ["The reference protocol reports 80 ms."], ABSTRACT, NOTES1),
        {"op": "move_slide", "from_index": 3, "to_index": 1, "expected_slide_hash": moved_hash}]
    structural_path = root / "spec-structural.json"
    dump(structural_path, structural_spec)
    revise(root, structural_path, structural_out)
    structural_sem = deck_semantics(Presentation(str(structural_out / "presentation.pptx")))
    assert structural_sem["slide_order"][0] == moved_id and deleted_id not in structural_sem["slide_order"]
    structural_wrapper = open_presentation(structural_out / "presentation.pptx")
    base_wrapper = open_presentation(structural_base)
    new_ids = set(structural_sem["slide_order"]) - set(s.slide_id for s in base_wrapper.slides)
    assert len(new_ids) == 1
    new_slide = next(s for s in structural_wrapper.slides if s.slide_id in new_ids)
    live_parts = [s.part.partname for s in structural_wrapper.slides]
    assert len(live_parts) == len(set(live_parts))
    # Existing slide3 must not be overwritten by len(slides)+1 after deletion.
    with zipfile.ZipFile(structural_base) as before_zip, zipfile.ZipFile(structural_out / "presentation.pptx") as after_zip:
        assert before_zip.read("ppt/slides/slide3.xml") == after_zip.read("ppt/slides/slide3.xml")
        assert after_zip.read(new_slide.part.partname.lstrip("/"))
    verify(root, structural_out)
    results.append({"name": "explicit delete/add/move structural revision with real layout", "kind": "positive", "passed": True,
                    "artifact": str(structural_out / "presentation.pptx")})

    # Transaction rejections leave every delivered byte unchanged.
    current_deck = main / "presentation.pptx"
    current_slide_hash = slide_precondition_hash(Presentation(str(current_deck)).slides[1])
    target = target_shape(current_deck, 2)
    base_conflict = fresh_negative_spec(root, main, "base-deck-hash-conflict", [])
    base_conflict_spec = load(base_conflict)
    base_conflict_spec["base_deck_sha256"] = "0" * 64
    dump(base_conflict, base_conflict_spec)
    assert_rejection(results, "base deck hash precondition conflict", root, main, base_conflict, ["base deck hash"])
    wrong = copy.deepcopy(target)
    wrong["expected_shape_hash"] = "0" * 64
    spec_path = fresh_negative_spec(root, main, "shape-precondition-conflict", [{"op": "replace_text", "slide_index": 2, "target": wrong, "scientific": True, "evidence": [TEXT80], "text": "The observation is 80 ms."}])
    assert_rejection(results, "target shape precondition conflict", root, main, spec_path, ["precondition"])

    other_hash = slide_precondition_hash(Presentation(str(current_deck)).slides[2])
    spec_path = fresh_negative_spec(root, main, "wrong-page-edit", [{"op": "set_notes", "slide_index": 2, "expected_slide_hash": other_hash, "scientific": False, "evidence": [], "notes": "A transition that must never land on the wrong page."}])
    assert_rejection(results, "wrong-page edit blocked by slide hash", root, main, spec_path, ["wrong-page", "precondition"])

    fake = dict(TEXT80, verbatim_quote="The response was 99 ms and this sentence is fabricated.")
    spec_path = fresh_negative_spec(root, main, "fabricated-quote", [{"op": "replace_text", "slide_index": 2, "target": target, "scientific": True, "evidence": [fake], "text": "The observation is 99 ms."}])
    assert_rejection(results, "fabricated source quote", root, main, spec_path, ["verbatim_quote"])

    spec_path = fresh_negative_spec(root, main, "fabricated-number-unit", [{"op": "replace_text", "slide_index": 2, "target": target, "scientific": True, "evidence": [TEXT80], "text": "The observation is 81 ms with a 2.5 °F increase."}])
    assert_rejection(results, "fabricated number and changed unit", root, main, spec_path, ["number/unit"])

    bad_box = dict(FIGURE_EVIDENCE, source_bbox=[50, 115, 550, 345])
    region = [{"slide_index": 2, "name": "source-figure", "rect_in": [.65, 3.0, 8.7, 4.1]}]
    spec_path = fresh_negative_spec(root, main, "wrong-figure-bbox", [{"op": "insert_figure", "slide_index": 2, "expected_slide_hash": current_slide_hash, "region": "source-figure", "evidence": bad_box, "pdf_bbox": bad_box["source_bbox"]}], region)
    assert_rejection(results, "wrong figure bbox missing complete caption", root, main, spec_path, ["caption", "crop"])

    miniature_region = [{"slide_index": 2, "name": "source-figure", "rect_in": [.65, 5.9, 2.4, 1.2]}]
    spec_path = fresh_negative_spec(root, main, "miniaturized-source-caption", [{"op": "insert_figure", "slide_index": 2, "expected_slide_hash": current_slide_hash, "region": "source-figure", "evidence": FIGURE_EVIDENCE, "pdf_bbox": FIGURE_EVIDENCE["source_bbox"]}], miniature_region)
    assert_rejection(results, "full but miniaturized source caption", root, main, spec_path, ["only", "pt"])

    spec_path = fresh_negative_spec(root, main, "over-page-add", [add_slide(4, "Synthetic study", "A controlled fixture anchors a measured response.", ["The reference protocol reports 80 ms."], ABSTRACT, NOTES1)])
    assert_rejection(results, "official slide-count overflow", root, main, spec_path, ["target_slide_count"])

    long_text = "The response was 80 ms. " * 80
    spec_path = fresh_negative_spec(root, main, "fixed-font-overflow", [{"op": "replace_text", "slide_index": 2, "target": target, "scientific": True, "evidence": [TEXT80], "text": long_text}])
    assert_rejection(results, "long-text overflow without auto-shrink", root, main, spec_path, ["overflows"])

    copied_notes = "The reported response is 80 ms."
    spec_path = fresh_negative_spec(root, main, "notes-copy-page", [{"op": "set_notes", "slide_index": 2, "expected_slide_hash": current_slide_hash, "scientific": False, "evidence": [], "notes": copied_notes}])
    assert_rejection(results, "notes copying visible slide", root, main, spec_path, ["copy", "duplicates"])

    missing_pdf_spec = base_fields(root, main, "v005", "v004")
    missing_pdf_spec["source_pdf"] = str(root / "absent.pdf")
    missing_pdf_spec["operations"] = []
    missing_path = root / "negative-specs" / "missing-source.json"
    dump(missing_path, missing_pdf_spec)
    assert_rejection(results, "missing source figure/PDF", root, main, missing_path, ["does not exist"])

    broken = root / "broken.pptx"
    broken.write_bytes(b"not a powerpoint zip")
    broken_out = out / "broken-deck-output"
    broken_spec = base_fields(root, broken_out, "v001", None, broken)
    broken_spec["official"] = official()
    broken_spec["operations"] = []
    broken_path = root / "negative-specs" / "broken-deck.json"
    dump(broken_path, broken_spec)
    assert_rejection(results, "damaged starting deck", root, broken_out, broken_path, ["Damaged", "unsupported"], output_exists=False)

    # Independent verifier detects unauthorized non-target beautification.
    tamper = out / "negative-nontarget"
    mutable_copytree(out / "verified-v2-control", tamper)
    prs = Presentation(str(tamper / "presentation.pptx"))
    prs.slides[0].shapes.title.text = "Unauthorized global beautification"
    prs.save(str(tamper / "presentation.pptx"))
    verify_negative(results, "non-target shape beautification tamper", root, tamper, ["shape_out_of_scope", "current_not_tip"])

    master = out / "negative-master"
    mutable_copytree(out / "verified-v2-control", master)
    alter_zip_part(master / "presentation.pptx", "ppt/slideMasters/")
    verify_negative(results, "template master modification", root, master, ["template_part_changed", "current_not_tip"])

    chain = out / "negative-chain"
    mutable_copytree(out / "verified-v2-control", chain)
    history = load(chain / "history.json")
    history["entries"][1]["parent"] = None
    dump(chain / "history.json", history)
    verify_negative(results, "version chain tamper", root, chain, ["version_chain_tamper", "version_parent_chain"])
    before_current = sha(chain / "presentation.pptx")
    next_spec = base_fields(root, chain, "v003", "v002")
    next_spec["operations"] = []
    dump(root / "negative-specs" / "chain-revise.json", next_spec)
    revise(root, root / "negative-specs" / "chain-revise.json", chain, expected=2)
    assert sha(chain / "presentation.pptx") == before_current

    rendering = out / "negative-render"
    mutable_copytree(out / "verified-v2-control", rendering)
    image = Image.open(rendering / "rendered" / "slide-002.png").convert("RGB")
    ImageDraw.Draw(image).rectangle((0, 0, 90, 90), fill=(255, 0, 0))
    image.save(rendering / "rendered" / "slide-002.png")
    verify_negative(results, "rendered PNG tamper", root, rendering, ["render_png_tamper", "render_png_pixel_tamper"])

    # Dynamic official output_contract binding and case mismatch remain honest.
    dynamic = out / "dynamic-contract"
    dynamic.mkdir()
    dump(dynamic / "result.json", {"case_id": "synthetic-dynamic", "status": "passed"})
    dump(dynamic / "verification.json", {"status": "passed"})
    dump(dynamic / "presentation.pptx", {"not": "used as a real deck; contract adapter fixture only"})
    dynamic_case = root / "dynamic-case.json"
    dump(dynamic_case, {"case_id": "synthetic-dynamic", "output_contract": {"type": "object", "properties": {"presentation_path": {"type": "string"}, "required_unknown": {"type": "string"}}}})
    response = command(RES / "harbor_case.py", "finalize", "--case", dynamic_case, "--task", root / "task.md", "--output-dir", dynamic, cwd=root)
    assert response["returncode"] == 1
    dynamic_result = load(dynamic / "result.json")
    assert dynamic_result["presentation_path"] == "presentation.pptx" and dynamic_result["required_unknown"] is None and dynamic_result["status"] == "partial"
    results.append({"name": "dynamic contract missing field => null/partial", "kind": "negative", "passed": True})
    dump(dynamic / "result.json", {"case_id": "wrong", "status": "partial"})
    response = command(RES / "harbor_case.py", "finalize", "--case", dynamic_case, "--task", root / "task.md", "--output-dir", dynamic, cwd=root)
    assert response["returncode"] != 0
    results.append({"name": "dynamic contract case_id mismatch rejected", "kind": "negative", "passed": True})

    # The completion contract now requires an explicit every-page review. This is
    # a synthetic gate-mechanics hook, not a claim of scientific visual inspection.
    review_args = [RES / "harbor_case.py", "review", "--case", root / "case.json", "--task", root / "task.md",
                   "--output-dir", main, "--note", "Synthetic gate-mechanics review hook; not scientific visual certification."]
    for rendered_page in sorted((main / "rendered").glob("slide-*.png")):
        review_args.extend(["--reviewed-file", rendered_page.name])
    response = command(*review_args, cwd=root)
    if response["returncode"] != 0:
        raise AssertionError("official every-page review fixture failed: " + str(response))
    response = command(RES / "harbor_case.py", "finalize", "--case", root / "case.json", "--task", root / "task.md", "--output-dir", main, cwd=root)
    if response["returncode"] != 0:
        raise AssertionError("official dynamic finalization failed: " + str(response))
    report = {"status": "passed", "test_count": len(results), "positive_count": sum(r["kind"] == "positive" for r in results),
              "negative_count": len(results) - sum(r["kind"] == "positive" for r in results), "tests": results,
              "main_output": str(main), "versions": [str(main / "versions" / (name + ".pptx")) for name in ("v001", "v002", "v003", "v004")],
              "representative_pngs": [str(out / name) for name in ("v1-slide-002.png", "v2-slide-002.png", "v3-slide-003.png", "rollback-v4-slide-002.png")],
              "limitations": ["Synthetic text/chart tests validate software and evidence mechanics, not scientific quality or official benchmark performance.",
                              "Text overflow uses deterministic geometric estimation plus actual PDF bounds; pixel-level overlap/aesthetics still require Agent visual review.",
                              "Hash-chain tamper evidence is integrity checking, not authenticated cryptography against an adversary who can rewrite every file."]}
    dump(out / "test-report.json", report)
    print(json.dumps({"status": "passed", "test_count": len(results), "positive": report["positive_count"], "negative": report["negative_count"],
                      "report": str(out / "test-report.json")}, ensure_ascii=False))
    return report


def main_cli():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", required=True, type=Path)
    args = parser.parse_args()
    run(args.out.resolve())


if __name__ == "__main__":
    main_cli()
