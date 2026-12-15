#!/usr/bin/env python3
"""Real set_shape_geometry transactions, rendering, scope and rejection tests.

Run after the original/helper/format/adaptation suites in the same new directory.
Third-party packages are used only to create disposable starting fixtures and for
read-only foreign opening.  Every formal production CLI uses the import poison.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import os
import subprocess
import sys
from pathlib import Path

from pptx import Presentation as ForeignPresentation

SKILL = Path(__file__).resolve().parents[1]
RES = SKILL / "resources"
sys.path.insert(0, str(SKILL / "tests"))
from selftest import TEXT80, base_fields, command, dump, load, mutable_copytree, official  # noqa: E402
from revision_core import deck_semantics, open_presentation, shape_record  # noqa: E402
from revise_deck import protected_parts  # noqa: E402
from format_audit import picture_measurement  # noqa: E402

EMU = 914400


def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def inches(rect):
    return [int(value) / EMU for value in rect]


def tree_hashes(root):
    root = Path(root)
    return {str(path.relative_to(root)).replace("\\", "/"): sha(path)
            for path in sorted(root.rglob("*")) if path.is_file()}


def title_shape(prs, slide_index):
    return next(shape for shape in prs.slides[slide_index - 1].shapes
                if shape.is_placeholder and "TITLE" in str(shape.placeholder_format.type))


def body_shape(prs, slide_index):
    return next(shape for shape in prs.slides[slide_index - 1].shapes
                if shape.is_placeholder and "TITLE" not in str(shape.placeholder_format.type)
                and getattr(shape, "has_text_frame", False) and shape.text.strip())


def shape_target(shape):
    actual = shape_record(shape)
    return {"shape_id": int(shape.shape_id), "name": shape.name,
            "expected_shape_hash": actual["expected_shape_hash"],
            "expected_text": actual.get("text", ""), "expected_bbox_emu": actual["bbox_emu"]}


def bare_target(shape):
    return {"shape_id": int(shape.shape_id), "name": shape.name}


def run(out):
    out = out.resolve()
    combined_path = out / "full-suite-report.json"
    required = [combined_path, out / "inventory" / "materials.json",
                out / "synthetic-inputs" / "starting-deck.pptx",
                out / "verified-v2-control" / "presentation.pptx",
                out / "adaptation-tests" / "test-report.json"]
    missing = [str(path) for path in required if not path.is_file()]
    if missing:
        raise AssertionError("Geometry prerequisites are missing: %s" % missing)
    combined = load(combined_path)
    assert combined["test_count"] == 60 and combined["status"] == "passed"
    agent = out / "geometry-tests"
    if agent.exists():
        raise AssertionError("Refusing to overwrite geometry evidence: " + str(agent))
    (agent / "cli-logs").mkdir(parents=True)
    (agent / "plans").mkdir()
    (agent / "specs").mkdir()
    os.environ["ACADEMIC_PPT_TEST_BLOCK_LOG"] = str(agent / "runtime-import-block.jsonl")
    root = out / "synthetic-inputs"
    original_inventory = out / "inventory"
    source_pdf = root / "source.pdf"
    results = []
    cli_counter = 0

    def record(name, kind, **details):
        results.append({"name": name, "kind": kind, "passed": True, **details})

    def cli(label, script, *args, expected=0):
        nonlocal cli_counter
        cli_counter += 1
        response = command(script, *args, cwd=root)
        entry = {"label": label, "script": str(script), "args": [str(value) for value in args], **response}
        dump(agent / "cli-logs" / ("%02d-%s.json" % (cli_counter, label)), entry)
        codes = {expected} if isinstance(expected, int) else set(expected)
        if response["returncode"] not in codes:
            raise AssertionError("%s exit %s not in %s\n%s\n%s" %
                                 (label, response["returncode"], sorted(codes), response["stdout"], response["stderr"]))
        return response

    def prepare(label, plan, output_dir, inventory=original_inventory, expected=0):
        plan_path = agent / "plans" / (label + ".plan.json")
        spec_path = agent / "specs" / (label + ".spec.json")
        dump(plan_path, plan)
        response = cli(label, RES / "prepare_spec.py", "--plan", plan_path, "--inventory", inventory,
                       "--output-dir", output_dir, "--out", spec_path, expected=expected)
        return response, spec_path, spec_path.with_suffix(".mapping.json"), plan_path

    def revise(label, spec, output_dir, expected=0):
        return cli(label, RES / "revise_deck.py", "--spec", spec, "--out", output_dir, expected=expected)

    def verify(label, output_dir, expected=0):
        response = cli(label, RES / "verify_revision.py", "--spec", output_dir / "revision-spec.json",
                       "--deck", output_dir / "presentation.pptx", "--out", output_dir,
                       "--render-mode", "fresh", expected=expected)
        return response, load(output_dir / "verification.json"), load(output_dir / "format-report.json")

    def direct_spec(label, output_dir, operations):
        entries = load(output_dir / "history.json")["entries"]
        revision_id = "v%03d" % (len(entries) + 1)
        spec = base_fields(root, output_dir, revision_id, entries[-1]["id"])
        spec.update({"official": official(), "reason": "Geometry regression: " + label,
                     "operations": operations})
        path = agent / "specs" / (label + ".direct.json")
        dump(path, spec)
        return path

    # 1. Begin with a real three-page starting deck.  Two titles on the same real
    # layout are deliberately displaced before the new lineage exists; one batch
    # restores both to the actual unchanged layout title bbox.
    original_starting = root / "starting-deck.pptx"
    shifted_starting = agent / "starting-title-drift.pptx"
    fixture = open_presentation(original_starting)
    desired_title = list(title_shape(fixture, 1).bbox_emu)
    for slide_index, delta in ((2, 91440), (3, 182880)):
        title = title_shape(fixture, slide_index)
        title.top = int(title.top) + delta
    fixture.save(str(shifted_starting))
    before_prs = open_presentation(shifted_starting)
    before_sem = deck_semantics(before_prs)
    assert len({slide["layout_partname"] for slide in before_sem["slides"]}) == 1
    assert all(title_shape(before_prs, index).bbox_emu != desired_title for index in (2, 3))
    starting_hash = sha(shifted_starting)
    original_starting_hash = sha(original_starting)

    geometry_inventory = agent / "inventory"
    for name in ("materials.json", "source-pages.json", "deck-inventory.json"):
        document = load(original_inventory / name)
        if name == "materials.json":
            document["actual_discovered_files"].append(
                {"path": str(shifted_starting.resolve()), "sha256": starting_hash, "suffix": ".pptx"})
        elif name == "deck-inventory.json":
            document["presentations"].append({"path": str(shifted_starting.resolve()), "sha256": starting_hash})
        dump(geometry_inventory / name, document)
    plan = {"source_pdf": {"role": "source_pdf"}, "base_deck": str(shifted_starting.resolve()),
            "official": official(), "reason": "Restore real same-layout title geometry without content edits.",
            "format_policy": {"uniform_title_geometry": True, "max_image_aspect_ratio_error": 0.002},
            "operations": [{"op": "set_shape_geometry", "slide_index": index,
                            "target": bare_target(title_shape(before_prs, index)),
                            "rect_in": inches(desired_title),
                            "reason": "align title/body to the actual layout-safe region"} for index in (2, 3)]}
    title_out = agent / "title-batch"
    response, title_spec, title_mapping, _ = prepare("title-prepare", plan, title_out, geometry_inventory)
    prepared = load(title_spec)
    assert [operation["op"] for operation in prepared["operations"]] == ["set_shape_geometry"] * 2
    for operation, slide_index in zip(prepared["operations"], (2, 3)):
        actual = shape_record(title_shape(before_prs, slide_index))
        target = operation["target"]
        assert target["expected_shape_hash"] == actual["expected_shape_hash"]
        assert target["expected_text"] == actual["text"]
        assert target["expected_bbox_emu"] == actual["bbox_emu"]
    assert not any("expected_shape_hash" in operation["target"] for operation in plan["operations"])
    revise("title-revise", title_spec, title_out)
    assert sha(shifted_starting) == starting_hash and sha(original_starting) == original_starting_hash
    after_sem = deck_semantics(open_presentation(title_out / "presentation.pptx"))
    after_prs = open_presentation(title_out / "presentation.pptx")
    assert all(title_shape(after_prs, index).bbox_emu == desired_title for index in (2, 3))
    before_slides = {slide["slide_id"]: slide for slide in before_sem["slides"]}
    after_slides = {slide["slide_id"]: slide for slide in after_sem["slides"]}
    geometry_ids = set()
    for slide_id in before_slides:
        old_shapes = {shape["shape_id"]: shape for shape in before_slides[slide_id]["shapes"]}
        new_shapes = {shape["shape_id"]: shape for shape in after_slides[slide_id]["shapes"]}
        assert old_shapes.keys() == new_shapes.keys()
        for shape_id in old_shapes:
            old, new = old_shapes[shape_id], new_shapes[shape_id]
            assert old.get("text", "") == new.get("text", "")
            if (slide_id, shape_id) in {(slide["slide_id"], title_shape(before_prs, slide["slide_index"]).shape_id)
                                        for slide in before_sem["slides"] if slide["slide_index"] in (2, 3)}:
                geometry_ids.add((slide_id, shape_id))
                assert new["bbox_emu"] == desired_title
                for key in ("name", "shape_type", "rotation", "paragraphs", "auto_size", "word_wrap"):
                    assert old.get(key) == new.get(key)
            else:
                assert old == new
    revision = load(title_out / "revision.json")
    assert {tuple(item) for item in revision["changes"]["permissions"]["geometry_shapes"]} == geometry_ids
    applied = revision["changes"]["applied_operations"]
    assert len(applied) == 2 and all(item["op"] == "set_shape_geometry" for item in applied)
    assert all(item["after_rect_emu"] == desired_title and item["before_text"] == item["after_text"] for item in applied)
    assert len(revision["changes"]["slide_diff"]) > 0
    assert len(load(title_out / "slide-diff.json")["applied_operations"]) == 2
    assert len(load(title_out / "result.json")["applied_operations"]) == 2
    assert protected_parts(shifted_starting) == protected_parts(title_out / "presentation.pptx")
    _, title_verification, title_format = verify("title-fresh-verify", title_out)
    assert title_verification["status"] == "passed" and title_format["all_pass"] and not title_format["issues"]
    title_independent_path = agent / "title-independent-format.json"
    cli("title-independent-format", RES / "format_audit.py", "--spec", title_out / "revision-spec.json",
        "--deck", title_out / "presentation.pptx", "--out", title_out, "--output", title_independent_path)
    assert load(title_independent_path)["all_pass"] is True
    foreign_json = agent / "crosscheck-title-python-pptx.json"
    process = subprocess.run([sys.executable, str(SKILL / "tests" / "crosscheck_pptx.py"),
                              "--deck", str(title_out / "presentation.pptx"), "--base", str(shifted_starting),
                              "--output-dir", str(title_out), "--json", str(foreign_json)],
                             cwd=str(root), stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                             encoding="utf-8", errors="replace", timeout=240)
    if process.returncode != 0:
        raise AssertionError("Title foreign crosscheck failed: " + process.stdout + process.stderr)
    assert load(foreign_json)["status"] == "passed"
    record("real starting-deck same-layout title batch restore + fresh LO/Poppler/format + foreign read-only crosscheck",
           "positive", title_rect_emu=desired_title, geometry_targets=sorted(geometry_ids),
           deck_sha256=sha(title_out / "presentation.pptx"), crosscheck=str(foreign_json))

    # 2. Resize/reposition the actual evidence-bound figure using its measured
    # native PNG/srcRect aspect.  The rect remains in a free region and grows the
    # figure slightly, so the independent source-caption legibility check remains
    # meaningful rather than being weakened.
    figure_out = agent / "figure-positive"
    mutable_copytree(out / "verified-v2-control", figure_out)
    figure_base_sem = deck_semantics(open_presentation(figure_out / "presentation.pptx"))
    figure_prs = open_presentation(figure_out / "presentation.pptx")
    figure_slide = figure_prs.slides[1]
    picture = next(shape for shape in figure_slide.shapes if shape.tag_kind == "pic")
    old_picture_hash = shape_record(picture)["image_sha256"]
    measurement = picture_measurement(figure_slide, picture, True, 0.002)
    assert measurement["measurable"] and measurement["pass"]
    width_emu = int(round(7.2 * EMU))
    height_emu = int(round(width_emu / measurement["source_aspect"]))
    figure_rect = [1.1, 3.05, width_emu / EMU, height_emu / EMU]
    assert inches(picture.bbox_emu) != figure_rect
    figure_plan = {"source_pdf": {"role": "source_pdf"}, "base_deck": str(figure_out / "presentation.pptx"),
                   "official": official(), "reason": "Evidence figure proportional resize/reposition regression.",
                   "operations": [{"op": "set_shape_geometry", "slide_index": 2, "target": bare_target(picture),
                                   "rect_in": figure_rect, "reason": "preserve scientific figure aspect in the layout-safe region"}]}
    _, figure_spec, _, _ = prepare("figure-prepare", figure_plan, figure_out)
    prepared_figure = load(figure_spec)["operations"][0]
    assert prepared_figure["target"]["expected_text"] == ""
    revise("figure-revise", figure_spec, figure_out)
    figure_after_prs = open_presentation(figure_out / "presentation.pptx")
    figure_after = next(shape for shape in figure_after_prs.slides[1].shapes if shape.shape_id == picture.shape_id)
    realized_rect = list(figure_after.bbox_emu)
    assert realized_rect == [int(round(value * EMU)) for value in figure_rect]
    assert shape_record(figure_after)["image_sha256"] == old_picture_hash
    gold = load(figure_out / "page-gold.json")
    binding = next(binding for page in gold["pages"] for binding in page["figure_evidence"]
                   if binding["shape_id"] == picture.shape_id)
    assert binding["display_bbox_emu"] == realized_rect
    _, figure_verification, figure_format = verify("figure-fresh-verify", figure_out)
    assert figure_verification["status"] == "passed" and figure_format["all_pass"]
    figure_independent_path = agent / "figure-independent-format.json"
    cli("figure-independent-format", RES / "format_audit.py", "--spec", figure_out / "revision-spec.json",
        "--deck", figure_out / "presentation.pptx", "--out", figure_out, "--output", figure_independent_path)
    assert load(figure_independent_path)["all_pass"] is True
    figure_measure = picture_measurement(figure_after_prs.slides[1], figure_after, True, 0.002)
    assert figure_measure["relative_error"] <= 0.002
    record("evidence figure aspect-safe resize/reposition updates page-gold and passes fresh verify/format", "positive",
           before_rect_emu=shape_record(picture)["bbox_emu"], after_rect_emu=realized_rect,
           source_aspect=figure_measure["source_aspect"], display_aspect=figure_measure["display_aspect"],
           relative_error=figure_measure["relative_error"], gold_display_bbox_emu=binding["display_bbox_emu"])

    # 3. A real 20% evidence-figure stretch is a safe revise rejection (exit 2),
    # not a commit followed by a format complaint.  Every delivered byte is watched.
    stretch_before = tree_hashes(figure_out)
    current = shape_record(figure_after)
    stretched_rect = [realized_rect[0] / EMU, realized_rect[1] / EMU,
                      realized_rect[2] * 1.20 / EMU, realized_rect[3] / EMU]
    stretch_spec = direct_spec("figure-20-percent-stretch", figure_out,
                               [{"op": "set_shape_geometry", "slide_index": 2,
                                 "target": shape_target(figure_after), "rect_in": stretched_rect,
                                 "reason": "negative: deliberate 20 percent display stretch"}])
    stretch = revise("figure-stretch-reject", stretch_spec, figure_out, expected=2)
    assert "aspect" in stretch["stderr"].lower()
    assert tree_hashes(figure_out) == stretch_before
    assert not (figure_out / "versions" / "v004.pptx").exists()
    record("evidence figure 20% stretch revise exit 2 with byte-identical uncommitted delivery", "negative",
           prospective_relative_error=abs(1.20 * figure_measure["display_aspect"] - figure_measure["source_aspect"])
                                      / figure_measure["source_aspect"], stderr=stretch["stderr"])

    # 4. Out-of-slide and occupied-shape collisions are independent failures on
    # the same still-valid title lineage; neither can create a v002 commit.
    bounds_before = tree_hashes(title_out)
    title_one = title_shape(after_prs, 1)
    oob_spec = direct_spec("title-out-of-bounds", title_out,
                           [{"op": "set_shape_geometry", "slide_index": 1, "target": shape_target(title_one),
                             "rect_in": [0.5, 0.3, 10.0, 1.0], "reason": "negative: outside actual slide"}])
    oob = revise("title-out-of-bounds-reject", oob_spec, title_out, expected=2)
    assert "outside" in oob["stderr"].lower() and tree_hashes(title_out) == bounds_before
    body_one = body_shape(after_prs, 1)
    collision_spec = direct_spec("title-collision", title_out,
                                 [{"op": "set_shape_geometry", "slide_index": 1, "target": shape_target(title_one),
                                   "rect_in": inches(body_one.bbox_emu), "reason": "negative: overlap occupied body"}])
    collision = revise("title-collision-reject", collision_spec, title_out, expected=2)
    assert "overlaps occupied non-target" in collision["stderr"] and tree_hashes(title_out) == bounds_before
    record("out-of-bounds and occupied-shape collision both revise-reject without commit", "negative",
           out_of_bounds_stderr=oob["stderr"], collision_stderr=collision["stderr"])

    # 5. A wrong shape hash fails directly.  Text+geometry on one shape is refused
    # by both prepare and revise instead of pretending to simulate a post-edit hash.
    mixed_before = tree_hashes(title_out)
    wrong_target = shape_target(title_shape(after_prs, 2))
    wrong_target["expected_shape_hash"] = "0" * 64
    wrong_spec = direct_spec("wrong-shape-precondition", title_out,
                             [{"op": "set_shape_geometry", "slide_index": 2, "target": wrong_target,
                               "rect_in": inches(title_shape(after_prs, 2).bbox_emu), "reason": "negative: wrong shape hash"}])
    wrong = revise("wrong-shape-reject", wrong_spec, title_out, expected=2)
    assert "precondition" in wrong["stderr"].lower() and tree_hashes(title_out) == mixed_before
    mixed_shape = body_shape(after_prs, 2)
    mixed_operations = [
        {"op": "replace_text", "slide_index": 2, "target": bare_target(mixed_shape),
         "scientific": True, "evidence": [TEXT80], "claim": "The mixed-operation fixture remains source-bound.",
         "text": "The observation is 80 ms with a 2.5 °C increase."},
        {"op": "set_shape_geometry", "slide_index": 2, "target": bare_target(mixed_shape),
         "rect_in": inches(mixed_shape.bbox_emu), "reason": "negative: stale same-shape geometry hash"}]
    mixed_plan = {"source_pdf": {"role": "source_pdf"}, "base_deck": str(title_out / "presentation.pptx"),
                  "official": official(), "reason": "Reject mixed text/geometry without forward-hash simulation.",
                  "operations": mixed_operations}
    mixed_prepare, mixed_spec_path, mixed_mapping_path, _ = prepare("mixed-prepare-reject", mixed_plan, title_out, expected=2)
    assert "split revisions" in mixed_prepare["stderr"].lower()
    assert not mixed_spec_path.exists() and not mixed_mapping_path.exists()
    direct_operations = copy.deepcopy(mixed_operations)
    direct_operations[0]["target"] = shape_target(mixed_shape)
    direct_operations[1]["target"] = shape_target(mixed_shape)
    mixed_spec = direct_spec("mixed-text-geometry", title_out, direct_operations)
    mixed = revise("mixed-revise-reject", mixed_spec, title_out, expected=2)
    assert "cannot combine text and geometry" in mixed["stderr"]
    assert tree_hashes(title_out) == mixed_before
    record("wrong shape precondition and same-shape text+geometry stale-hash combination rejected without commit", "negative",
           wrong_shape_stderr=wrong["stderr"], prepare_stderr=mixed_prepare["stderr"], revise_stderr=mixed["stderr"])

    # 6. Independent verification still detects a style change on an explicitly
    # permitted geometry target; geometry scope is not a blanket XML waiver.
    style_out = agent / "style-tamper"
    mutable_copytree(title_out, style_out)
    tamper = ForeignPresentation(str(style_out / "presentation.pptx"))
    tamper_title = tamper.slides[1].shapes.title
    run0 = tamper_title.text_frame.paragraphs[0].runs[0]
    run0.font.bold = False if run0.font.bold is not False else True
    tamper.save(str(style_out / "presentation.pptx"))
    _, style_verification, _ = verify("geometry-style-tamper-verify", style_out, expected=1)
    style_codes = {item["code"] for item in style_verification["issues"]}
    assert {"geometry_non_bbox_drift", "current_not_tip"} <= style_codes
    record("independent geometry scope audit detects target run-style tamper rather than waiving all XML", "negative",
           observed_codes=sorted(style_codes), style_output=str(style_out))

    if len(results) != 6:
        raise AssertionError("Geometry test count drifted without explicit update: %d" % len(results))
    report = {"schema": "geometry-selftest/1", "status": "passed", "test_count": len(results),
              "positive_count": sum(item["kind"] == "positive" for item in results),
              "negative_count": sum(item["kind"] == "negative" for item in results),
              "tests": results, "run_directory": str(out),
              "actual_measurements": {"title_rect_emu": desired_title,
                                      "figure_source_aspect": figure_measure["source_aspect"],
                                      "figure_display_aspect": figure_measure["display_aspect"],
                                      "figure_relative_error": figure_measure["relative_error"]},
              "limitations": ["Synthetic real decks test OOXML/LO/Poppler software behavior, not scientific quality or official scores.",
                              "Collision epsilon is exactly 0.1 pt (1270 EMU); only evidence-bound pictures receive mandatory aspect enforcement."],
              "official_score": None}
    dump(agent / "test-report.json", report)
    combined["geometry_test_count"] = len(results)
    combined["test_count"] += len(results)
    combined["positive_count"] += report["positive_count"]
    combined["negative_count"] += report["negative_count"]
    combined["geometry_report"] = str(agent / "test-report.json")
    combined["geometry_crosscheck_report"] = str(foreign_json)
    dump(combined_path, combined)
    print(json.dumps({"status": "passed", "geometry_test_count": len(results),
                      "total_test_count": combined["test_count"], "report": str(agent / "test-report.json"),
                      "combined_report": str(combined_path)}, ensure_ascii=False))
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", required=True, type=Path,
                        help="Directory already containing the passed original/helper/format/adaptation 60-test run")
    args = parser.parse_args()
    run(args.out)


if __name__ == "__main__":
    main()
