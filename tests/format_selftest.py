#!/usr/bin/env python3
"""Real format/font/render regression tests for the template-format adapter.

Third-party packages are used only by the already generated fixtures and the
read-only foreign-reader crosscheck.  Every production revise/verify/format CLI
is invoked through selftest.command with the third-party import poison active.
"""
from __future__ import annotations

import argparse
import copy
import json
import os
import subprocess
import sys
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

from pptx import Presentation as ForeignPresentation  # read-only crosscheck assertion

SKILL = Path(__file__).resolve().parents[1]
RES = SKILL / "resources"
sys.path.insert(0, str(SKILL / "tests"))
from selftest import (ABSTRACT, TEXT80, alter_zip_part, base_fields, command, dump, load,  # noqa: E402
                      mutable_copytree, official, target_shape)
from revision_core import deck_semantics, open_presentation, sha  # noqa: E402
from ooxml_deck import NS, Presentation, qn  # noqa: E402
from verify_revision import audit_editable_layout  # noqa: E402


def check(report, name):
    return next(item for item in report["checks"] if item["id"] == name)


def codes(report):
    return {item["code"] for item in report.get("issues", [])}


def assert_and_schema(report):
    assert isinstance(report.get("checks"), list) and report["checks"]
    for item in report["checks"]:
        assert {"required", "measured", "pass"} <= set(item)
        assert isinstance(item["pass"], bool)
    assert report["all_pass"] is all(item["pass"] for item in report["checks"])
    assert report["status"] == ("passed" if report["all_pass"] else "failed")
    assert len(report["output_format_summary"]["slides"]) == report["output_format_summary"]["slide_count"]
    for slide in report["output_format_summary"]["slides"]:
        assert {"title_placeholders", "body_placeholders", "pictures", "rendered_output"} <= set(slide)


def standalone(root, case, output, expected=0):
    response = command(RES / "format_audit.py", "--spec", case / "revision-spec.json",
                       "--deck", case / "presentation.pptx", "--out", case, "--output", output, cwd=root)
    if response["returncode"] != expected:
        raise AssertionError("standalone format audit exit %s != %s\n%s\n%s" %
                             (response["returncode"], expected, response["stdout"], response["stderr"]))
    if expected in (0, 1):
        report = load(output)
        assert_and_schema(report)
        return report
    return None


def verify(root, case, expected=0):
    response = command(RES / "verify_revision.py", "--spec", case / "revision-spec.json",
                       "--deck", case / "presentation.pptx", "--out", case, "--render-mode", "fresh", cwd=root)
    if response["returncode"] != expected:
        raise AssertionError("verify exit %s != %s\n%s\n%s" % (response["returncode"], expected, response["stdout"], response["stderr"]))
    report = load(case / "format-report.json")
    assert_and_schema(report)
    verification = load(case / "verification.json")
    assert verification["format_all_pass"] is report["all_pass"]
    assert verification["format_report"] == "format-report.json"
    assert load(case / "result.json")["format_report"] == "format-report.json"
    return report, verification, response


def target_typefaces(deck, slide_index, shape_id):
    """Directly inspect real slide XML, independently of the production wrapper."""
    with zipfile.ZipFile(deck) as archive:
        root = ET.fromstring(archive.read("ppt/slides/slide%d.xml" % slide_index))
    for shape in root.findall(".//p:sp", NS):
        identity = shape.find("p:nvSpPr/p:cNvPr", NS)
        if identity is None or int(identity.get("id")) != int(shape_id):
            continue
        records = []
        for run in shape.findall(".//a:r", NS):
            text = run.find(qn("a:t"))
            if text is None or not (text.text or "").strip():
                continue
            rpr = run.find(qn("a:rPr"))
            latin = rpr.find(qn("a:latin")) if rpr is not None else None
            east_asian = rpr.find(qn("a:ea")) if rpr is not None else None
            records.append({"text": text.text, "latin": latin.get("typeface") if latin is not None else None,
                            "ea": east_asian.get("typeface") if east_asian is not None else None})
        return records
    raise AssertionError("Target shape was not found in actual slide XML")


def create_font_case(root, cases, name, family, cjk=None):
    out = cases / name
    spec = base_fields(root, out, "v001", None, root / "starting-deck.pptx")
    spec["official"] = official()
    spec["font_policy"] = {"font_family": family, "title_pt": 30, "body_pt": 20, "caption_pt": 18}
    if cjk is not None:
        spec["font_policy"]["cjk_font_family"] = cjk
    target = target_shape(root / "starting-deck.pptx", 2)
    spec["operations"] = [{"op": "replace_bullets", "slide_index": 2, "target": target,
                           "scientific": True, "evidence": [TEXT80],
                           "claim": "The source-bound response remains unchanged while the target font is explicit.",
                           "bullets": ["The observation is 80 ms with a 2.5 °C increase."]}]
    path = cases / "specs" / (name + ".json")
    dump(path, spec)
    response = command(RES / "revise_deck.py", "--spec", path, "--out", out, cwd=root)
    if response["returncode"] != 0:
        raise AssertionError("font fixture revision failed: " + str(response))
    return out, target


def run(out):
    out = out.resolve()
    agent = out / "format-tests"
    if agent.exists():
        raise AssertionError("Refusing to overwrite format test evidence: " + str(agent))
    required = [out / "full-suite-report.json", out / "agent-tools" / "prepared-main" / "presentation.pptx",
                out / "verified-v2-control" / "presentation.pptx"]
    missing = [str(path) for path in required if not path.is_file()]
    if missing:
        raise AssertionError("Run original/helper suites first; missing: %s" % missing)
    combined = load(out / "full-suite-report.json")
    assert combined["test_count"] == 43 and combined["status"] == "passed"
    agent.mkdir(parents=True)
    logs = agent / "cli-logs"
    logs.mkdir()
    os.environ["ACADEMIC_PPT_TEST_BLOCK_LOG"] = str(agent / "runtime-import-block.jsonl")
    root = out / "synthetic-inputs"
    cases = agent / "cases"
    cases.mkdir()
    results = []
    cli_counter = 0

    def record(name, kind="positive", **details):
        results.append({"name": name, "kind": kind, "passed": True, **details})

    def logged_cli(label, function, *args, **kwargs):
        nonlocal cli_counter
        cli_counter += 1
        value = function(*args, **kwargs)
        dump(logs / ("%02d-%s.json" % (cli_counter, label)), {"label": label, "kwargs": str(kwargs)})
        return value

    # 1. The current valid prepared v002 deck integrates a fresh render + format
    # audit.  A standalone run recomputes identical checks without touching it.
    prepared = out / "agent-tools" / "prepared-main"
    integrated, verification, _ = logged_cli("prepared-fresh-verify", verify, root, prepared)
    assert integrated["all_pass"] and verification["status"] == "passed"
    assert not integrated["issues"]
    independent_path = agent / "prepared-independent.json"
    independent = logged_cli("prepared-independent", standalone, root, prepared, independent_path)
    assert independent["all_pass"] and independent["issues"] == integrated["issues"]
    assert independent["checks"] == integrated["checks"], "Standalone measured/required/pass checks differ from integrated audit"
    before = sha(independent_path)
    response = command(RES / "format_audit.py", "--spec", prepared / "revision-spec.json",
                       "--deck", prepared / "presentation.pptx", "--out", prepared,
                       "--output", independent_path, cwd=root)
    assert response["returncode"] == 2 and sha(independent_path) == before
    record("prepared deck integrated fresh verify all_pass + identical standalone recomputation + no overwrite",
           format_report=str(prepared / "format-report.json"), independent_report=str(independent_path),
           check_ids=[item["id"] for item in integrated["checks"]])

    # 2. Null family preserves actual explicit Arial inherited from the starting
    # deck and produces no font drift or imaginary default requirement.
    revision = load(prepared / "revision.json")
    assert revision["font_policy"]["font_family"] is None
    edited = next(op for op in revision["changes"]["applied_operations"] if op["op"] == "replace_bullets")
    before_runs = target_typefaces(root / "starting-deck.pptx", 3, edited["shape_id"])
    after_runs = target_typefaces(prepared / "presentation.pptx", 3, edited["shape_id"])
    assert before_runs and after_runs
    assert [run["latin"] for run in before_runs] == [run["latin"] for run in after_runs]
    assert all(run["latin"] == "Arial" for run in after_runs)
    layout_issues = []
    audit_editable_layout(deck_semantics(open_presentation(prepared / "presentation.pptx")), revision, layout_issues)
    assert not [item for item in layout_issues if item["code"] == "font_family_drift"]
    assert not check(integrated, "fonts")["measured"]["requirements"]
    assert check(integrated, "fonts")["measured"]["policy_explicit"] is False
    record("font_family=null inherits/preserves explicit template Arial without drift or default-font requirement",
           before_fonts=before_runs, after_fonts=after_runs)

    # 3. Existing Arial is an explicit target requirement: production writes real
    # a:latin and optional a:ea; system and fresh PDF measurements both match.
    arial, arial_target = create_font_case(root, cases, "explicit-arial", "Arial", "Arial")
    arial_report, arial_verification, _ = logged_cli("arial-fresh-verify", verify, root, arial)
    actual_target_runs = target_typefaces(arial / "presentation.pptx", 2, arial_target["shape_id"])
    assert actual_target_runs and all(run["latin"] == "Arial" and run["ea"] == "Arial" for run in actual_target_runs)
    requirements = check(arial_report, "fonts")["measured"]["requirements"]
    assert {item["role"] for item in requirements} == {"latin", "cjk"}
    assert all(item["ooxml_requirement_present"] and item["system_available"] and item["rendered_match"] for item in requirements)
    rendered_raw = sorted({font for item in requirements for font in item["rendered_raw_fonts"]})
    assert rendered_raw and any("Arial" in font for font in rendered_raw)
    assert arial_verification["status"] == "passed"
    record("explicit available Arial writes target a:latin/a:ea and passes real system + PDF rendered-font checks",
           target_runs=actual_target_runs, rendered_fonts_raw=rendered_raw,
           system_matches=[item["fc_match"] for item in requirements],
           report=str(arial / "format-report.json"))

    # 4. A nonexistent family is genuinely written to OOXML, but exact discovery
    # and LO/Poppler rendering reject it rather than accepting the fallback.
    missing_name = "Definitely Missing Font 710FBC72"
    missing, missing_target = create_font_case(root, cases, "missing-font", missing_name)
    missing_report, missing_verification, _ = logged_cli("missing-font-fresh-verify", verify, root, missing, expected=1)
    actual_missing_runs = target_typefaces(missing / "presentation.pptx", 2, missing_target["shape_id"])
    assert actual_missing_runs and all(run["latin"] == missing_name for run in actual_missing_runs)
    missing_requirement = check(missing_report, "fonts")["measured"]["requirements"][0]
    assert missing_requirement["ooxml_requirement_present"] is True
    assert missing_requirement["system_available"] is False
    assert missing_requirement["rendered_match"] is False
    assert missing_requirement["fc_match"].get("fallback_not_satisfaction") is True
    assert {"font_system_unavailable", "font_rendered_missing_or_substituted"} <= codes(missing_report)
    assert missing_verification["status"] == "failed"
    assert {"font_system_unavailable", "font_rendered_missing_or_substituted"} <= codes(missing_verification)
    record("nonexistent explicit font has real OOXML request but system/render substitution is nonpass", "negative",
           requested=missing_name, ooxml_runs=actual_missing_runs,
           fc_match=missing_requirement["fc_match"], rendered_fonts_raw=missing_requirement["rendered_raw_fonts"],
           observed_codes=sorted(codes(missing_report)))

    # 5. Stretch the actual evidence-bound figure, not a decorative image.  Fresh
    # LO output keeps render evidence current; the format issue remains visible
    # alongside (not hidden by) expected hash/history tamper issues.
    image_case = cases / "image-aspect"
    mutable_copytree(out / "verified-v2-control", image_case)
    prs = Presentation(str(image_case / "presentation.pptx"))
    picture = next(shape for shape in prs.slides[1].shapes if shape.tag_kind == "pic")
    old_width = picture.width
    picture.width = int(old_width * 1.20)
    prs.save(str(image_case / "presentation.pptx"))
    image_report, _, _ = logged_cli("image-fresh-verify", verify, root, image_case, expected=1)
    image_check = check(image_report, "image_aspect_ratio")
    distorted = next(item for item in image_check["measured"]["pictures"] if item["shape_id"] == picture.shape_id)
    assert distorted["native_png_width"] > 0 and distorted["native_png_height"] > 0
    assert distorted["relative_error"] > distorted["max_relative_error"]
    assert not image_check["pass"] and "image_aspect_ratio" in codes(image_report)
    image_independent = logged_cli("image-independent", standalone, root, image_case,
                                   agent / "image-independent.json", expected=1)
    assert "image_aspect_ratio" in codes(image_independent)
    record("actual source figure display stretch produces native/display aspect nonpass", "negative",
           old_width_emu=old_width, new_width_emu=picture.width,
           measurement={key: distorted[key] for key in ("source_aspect", "display_aspect", "relative_error", "max_relative_error", "srcRect")},
           all_format_codes=sorted(codes(image_report)))

    # 6. Move one actual title on a shared layout; all title/body positions remain
    # recorded and only that layout's uniformity becomes nonpass.
    title_case = cases / "title-geometry"
    mutable_copytree(prepared, title_case)
    prs = Presentation(str(title_case / "presentation.pptx"))
    title = next(shape for shape in prs.slides[1].shapes if shape.is_placeholder and shape.placeholder_format.raw_type == "title")
    original_title_bbox = list(title.bbox_emu)
    title.top = title.top + 91440
    assert list(title.bbox_emu) == [original_title_bbox[0], original_title_bbox[1] + 91440,
                                    original_title_bbox[2], original_title_bbox[3]]
    prs.save(str(title_case / "presentation.pptx"))
    title_report, _, _ = logged_cli("title-fresh-verify", verify, root, title_case, expected=1)
    title_check = check(title_report, "same_layout_title_geometry")
    assert not title_check["pass"] and "same_layout_title_geometry" in codes(title_report)
    changed_group = next(item for item in title_check["measured"]["layout_groups"] if item["title_count"] > 1)
    assert len(changed_group["distinct_bboxes"]) > 1
    assert all(slide["body_placeholders"] for slide in title_report["output_format_summary"]["slides"])
    record("same-layout title geometry drift nonpass with all title/body bboxes recorded", "negative",
           original_bbox_emu=original_title_bbox, changed_bbox_emu=list(title.bbox_emu),
           distinct_bboxes=changed_group["distinct_bboxes"])

    # 7. A comment-only master byte change is still a real signature failure.
    signature_case = cases / "template-signature"
    mutable_copytree(prepared, signature_case)
    alter_zip_part(signature_case / "presentation.pptx", "ppt/slideMasters/")
    signature_report, _, _ = logged_cli("signature-fresh-verify", verify, root, signature_case, expected=1)
    signature_check = check(signature_report, "template_signature")
    assert not signature_check["pass"] and "template_signature" in codes(signature_report)
    assert signature_check["measured"]["changed_or_missing_parts"]
    assert signature_check["measured"]["base_selection"] == "versions/v001.spec.json:first_base"
    record("original target master byte tamper fails template signature against immutable first base", "negative",
           changed_parts=signature_check["measured"]["changed_or_missing_parts"])

    # 8/9. Use the real theme dk1=sysClr windowText(lastClr=000000) and
    # lt1=sysClr window(lastClr=FFFFFF).  Positive and impossible negative both
    # derive from exactly the same measured WCAG ratio, never a canned value.
    contrast_positive = cases / "contrast-positive"
    mutable_copytree(prepared, contrast_positive)
    positive_spec = load(contrast_positive / "revision-spec.json")
    positive_spec["format_policy"] = {"required_contrast_pairs": [["dk1", "lt1"]]}
    dump(contrast_positive / "revision-spec.json", positive_spec)
    positive_report = logged_cli("contrast-positive", standalone, root, contrast_positive,
                                 agent / "contrast-positive.json")
    pair = check(positive_report, "theme_contrast")["measured"]["pairs"][0]
    assert pair["pass"] and positive_report["all_pass"]
    actual_ratios = [item["contrast_ratio"] for item in pair["measured"]]
    assert actual_ratios and all(value > 1 for value in actual_ratios)
    assert all(item["text"]["kind"] == "sysClr" and item["background"]["kind"] == "sysClr" for item in pair["measured"])
    record("actual theme dk1/lt1 WCAG contrast positive with raw sysClr and measured luminance",
           ratios=actual_ratios, measurements=pair["measured"])

    contrast_negative = cases / "contrast-negative"
    mutable_copytree(prepared, contrast_negative)
    negative_spec = load(contrast_negative / "revision-spec.json")
    negative_spec["format_policy"] = {"required_contrast_pairs": [["dk1", "lt1"]],
                                      "minimum_contrast_ratio": 21.0001}
    dump(contrast_negative / "revision-spec.json", negative_spec)
    negative_report = logged_cli("contrast-negative", standalone, root, contrast_negative,
                                 agent / "contrast-negative.json", expected=1)
    negative_pair = check(negative_report, "theme_contrast")["measured"]["pairs"][0]
    assert not negative_pair["pass"] and "theme_contrast" in codes(negative_report)
    negative_ratios = [item["contrast_ratio"] for item in negative_pair["measured"]]
    assert negative_ratios == actual_ratios and all(value <= 21 for value in negative_ratios)
    record("same real theme contrast fails a strict physically impossible threshold", "negative",
           ratios=negative_ratios, required_minimum=21.0001)

    # 10. Dynamic Harbor contracts recognize reasonable format aliases.
    dynamic = agent / "dynamic-contract"
    dynamic.mkdir()
    dump(dynamic / "result.json", {"case_id": "format-dynamic", "status": "passed"})
    dump(dynamic / "verification.json", {"status": "passed"})
    dump(dynamic / "presentation.pptx", {"adapter_fixture": True})
    dump(dynamic / "format-report.json", independent)
    dynamic_case = agent / "dynamic-case.json"
    dump(dynamic_case, {"case_id": "format-dynamic", "output_contract":
                        ["format_report", "format_audit", "format_audit_path", "format_report_path"]})
    response = command(RES / "harbor_case.py", "finalize", "--case", dynamic_case,
                       "--task", root / "task.md", "--output-dir", dynamic, cwd=root)
    # This adapter-only fixture has no real rendered pages: aliases must resolve,
    # while the independent every-page review gate legitimately keeps it partial.
    assert response["returncode"] == 1, response
    dynamic_result = load(dynamic / "result.json")
    for field in ("format_report", "format_audit", "format_audit_path", "format_report_path"):
        assert dynamic_result[field] == "format-report.json"
    assert dynamic_result["contract_complete"] and dynamic_result["status"] == "partial"
    record("dynamic Harbor output_contract resolves format aliases without bypassing the visual-review gate")

    # 11. AST covers the new production file and every standalone formal audit ran
    # with imports poisoned.  No pip/optional package becomes a runtime dependency.
    guard_json = agent / "import-guard.json"
    response = command(SKILL / "tests" / "import_guard.py", "--resources", RES, "--json", guard_json, cwd=root)
    assert response["returncode"] == 0
    guard = load(guard_json)
    assert guard["file_count"] == 18 and guard["status"] == "passed" and not guard["violations"]
    assert "format_audit.py" in {item["file"] for item in guard["files"]}
    poison = [json.loads(line) for line in (agent / "runtime-import-block.jsonl").read_text(encoding="utf-8").splitlines() if line.strip()]
    format_invocations = [entry for entry in poison if Path(entry["argv"][0]).name == "format_audit.py"]
    assert len(format_invocations) >= 5
    assert all(set(("pptx", "pymupdf", "PIL", "numpy")) <= set(entry["blocked"]) for entry in format_invocations)
    record("AST covers all 18 stdlib resources and every new formal format CLI uses import poison",
           guard_report=str(guard_json), poisoned_format_invocations=len(format_invocations))

    # 12. Foreign python-pptx opens the real explicit-font output read-only; its
    # fresh LO PDF/PNG verification was already required in test 3.
    foreign = ForeignPresentation(str(arial / "presentation.pptx"))
    assert len(foreign.slides) == 3
    crosscheck_json = agent / "crosscheck-arial-python-pptx.json"
    process = subprocess.run([sys.executable, str(SKILL / "tests" / "crosscheck_pptx.py"),
                              "--deck", str(arial / "presentation.pptx"), "--base", str(root / "starting-deck.pptx"),
                              "--output-dir", str(arial), "--json", str(crosscheck_json)],
                             cwd=str(root), stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                             encoding="utf-8", errors="replace", timeout=240)
    if process.returncode != 0:
        raise AssertionError("Foreign crosscheck failed: " + process.stdout + process.stderr)
    crosscheck = load(crosscheck_json)
    assert crosscheck["status"] == "passed" and crosscheck["history_entries_checked"] == 1
    assert (arial / "rendered" / "presentation.pdf").is_file() and (arial / "rendered" / "slide-002.png").is_file()
    record("real explicit-font PPTX passes read-only python-pptx crosscheck and retains fresh LO PDF/PNG",
           foreign_reader=crosscheck["foreign_reader"], crosscheck_report=str(crosscheck_json),
           pdf_sha256=load(arial / "render-result.json")["pdf_sha256"])

    if len(results) != 12:
        raise AssertionError("Format test count drifted without explicit update: %d" % len(results))
    report = {"schema": "format-selftest/1", "status": "passed", "test_count": len(results),
              "positive_count": sum(item["kind"] == "positive" for item in results),
              "negative_count": sum(item["kind"] == "negative" for item in results),
              "tests": results, "run_directory": str(out),
              "actual_measurements": {"arial_rendered_fonts_raw": rendered_raw,
                                      "missing_font_requested": missing_name,
                                      "missing_font_fallback": missing_requirement["fc_match"],
                                      "figure_relative_error": distorted["relative_error"],
                                      "theme_dk1_lt1_contrast_ratios": actual_ratios},
              "limitations": ["Synthetic fixtures test real OOXML/system/PDF/PNG behavior, not scientific quality or official benchmark scores.",
                              "Theme fallback is recorded as a fallback observation, not a complete paragraph/list-style resolver.",
                              "Unbound decorative pictures are inventoried but are not failed for aspect ratio without an evidence/policy target.",
                              "Hash-chain anomalies remain integrity evidence only and never replace the named format failure."],
              "official_score": None}
    dump(agent / "test-report.json", report)
    combined["format_test_count"] = len(results)
    combined["test_count"] += len(results)
    combined["positive_count"] += report["positive_count"]
    combined["negative_count"] += report["negative_count"]
    combined["format_report"] = str(agent / "test-report.json")
    combined["format_ast_guard_report"] = str(guard_json)
    combined["format_crosscheck_report"] = str(crosscheck_json)
    dump(out / "full-suite-report.json", combined)
    print(json.dumps({"status": "passed", "format_test_count": len(results),
                      "total_test_count": combined["test_count"], "report": str(agent / "test-report.json"),
                      "combined_report": str(out / "full-suite-report.json")}, ensure_ascii=False))
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", required=True, type=Path, help="Directory already containing the real original+helper 43-test run")
    args = parser.parse_args()
    run(args.out)


if __name__ == "__main__":
    main()
