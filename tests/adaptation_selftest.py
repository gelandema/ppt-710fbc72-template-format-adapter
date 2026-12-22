#!/usr/bin/env python3
"""Five real CLI tests for optional starting-deck/template adaptation.

The old three-page starting deck and a distinct empty derivative of the existing
synthetic template are real inspected inputs.  Formal production CLIs run with
third-party imports poisoned; python-pptx is used only by existing test helpers
and the final read-only foreign-reader crosscheck.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import os
import subprocess
import sys
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

SKILL = Path(__file__).resolve().parents[1]
RES = SKILL / "resources"
sys.path.insert(0, str(SKILL / "tests"))
from selftest import TEXT80, command, dump, load, official, target_shape  # noqa: E402
from adaptation_core import source_slide_records  # noqa: E402
from ooxml_deck import NS  # noqa: E402


def template_parts(deck):
    """Master/layout/theme XML only; newly generated notesMasters are out of scope."""
    with zipfile.ZipFile(deck) as archive:
        return {name: hashlib.sha256(archive.read(name)).hexdigest() for name in archive.namelist()
                if name.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/")) and name.endswith(".xml")}


def check(report, name):
    return next(item for item in report["checks"] if item["id"] == name)


def make_distinct_target(template, target):
    """Keep a real empty template but make its master/theme identity distinct."""
    changed_theme = False
    with zipfile.ZipFile(template) as source, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as output:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename == "ppt/slideMasters/slideMaster1.xml":
                marker = b"<!-- distinct adaptation target master -->"
                # A trailing XML comment is legal after the document element and
                # avoids assuming a particular producer's namespace prefix.
                data = data + marker
                assert marker in data
            elif info.filename.startswith("ppt/theme/") and info.filename.endswith(".xml"):
                root = ET.fromstring(data)
                accent = root.find(".//a:clrScheme/a:accent1/a:srgbClr", NS)
                if accent is not None:
                    accent.set("val", "C00000")
                    data = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
                            ET.tostring(root, encoding="utf-8"))
                    changed_theme = True
            output.writestr(info, data)
    assert changed_theme


def assert_check_schema(report):
    assert report["all_pass"] is all(item["pass"] is True for item in report["checks"])
    for item in report["checks"]:
        assert {"required", "measured", "pass"} <= set(item)
        assert isinstance(item["pass"], bool)


def run(out):
    out = out.resolve()
    combined_path = out / "full-suite-report.json"
    if not combined_path.is_file():
        raise AssertionError("Run original/helper/format suites first; full-suite-report.json is missing.")
    combined = load(combined_path)
    assert combined["test_count"] == 55 and combined["status"] == "passed"
    agent = out / "adaptation-tests"
    if agent.exists():
        raise AssertionError("Refusing to overwrite adaptation test evidence: " + str(agent))
    agent.mkdir()
    logs = agent / "cli-logs"
    logs.mkdir()
    os.environ["ACADEMIC_PPT_TEST_BLOCK_LOG"] = str(agent / "runtime-import-block.jsonl")
    root = out / "synthetic-inputs"
    inputs = agent / "fixture-inputs"
    inputs.mkdir()
    source_pdf = inputs / "source.pdf"
    starting = inputs / "starting-deck.pptx"
    target = inputs / "target-template.pptx"
    source_pdf.write_bytes((root / "source.pdf").read_bytes())
    starting.write_bytes((root / "starting-deck.pptx").read_bytes())
    make_distinct_target(root / "template.pptx", target)
    case = inputs / "case.json"
    dump(case, {"case_id": "synthetic-template-adaptation", "source_pdf": "source.pdf",
                "starting_deck": "starting-deck.pptx", "template": "target-template.pptx",
                "output_contract": ["presentation_path", "verification", "format_report"]})
    task = inputs / "task.md"
    task.write_text("Synthetic adaptation only: exactly 3 slides, English, 9 minutes, synthetic technical reviewers. Migrate identity from the old starting deck into the distinct empty target template.\n", encoding="utf-8")
    inventory_dir = agent / "inventory"
    counter = 0

    def cli(label, script, *args, expected=0):
        nonlocal counter
        counter += 1
        response = command(script, *args, cwd=inputs)
        dump(logs / ("%02d-%s.json" % (counter, label)),
             {"label": label, "script": str(script), "args": [str(x) for x in args], **response})
        allowed = {expected} if isinstance(expected, int) else set(expected)
        if response["returncode"] not in allowed:
            raise AssertionError("%s exit %s not in %s\n%s\n%s" %
                                 (label, response["returncode"], sorted(allowed), response["stdout"], response["stderr"]))
        return response

    def prepare(label, plan, output_dir, expected=0):
        plan_path = agent / "plans" / (label + ".plan.json")
        spec_path = agent / "specs" / (label + ".spec.json")
        dump(plan_path, plan)
        response = cli(label, RES / "prepare_spec.py", "--plan", plan_path, "--inventory", inventory_dir,
                       "--output-dir", output_dir, "--out", spec_path, expected=expected)
        return response, spec_path, spec_path.with_suffix(".mapping.json")

    def verify(label, output_dir):
        return cli(label, RES / "verify_revision.py", "--spec", output_dir / "revision-spec.json",
                   "--deck", output_dir / "presentation.pptx", "--out", output_dir,
                   "--render-mode", "fresh")

    def standalone(label, output_dir, report_path):
        cli(label, RES / "format_audit.py", "--spec", output_dir / "revision-spec.json",
            "--deck", output_dir / "presentation.pptx", "--out", output_dir, "--output", report_path)
        report = load(report_path)
        assert_check_schema(report)
        assert report["all_pass"] and check(report, "adaptation")["pass"]
        return report

    cli("inspect-adaptation-inputs", RES / "inspect_materials.py", "--case", case, "--task", task,
        "--input-dir", inputs, "--out", inventory_dir)
    original_hashes = {role: hashlib.sha256(path.read_bytes()).hexdigest()
                       for role, path in (("source_pdf", source_pdf), ("starting", starting), ("target", target))}
    assert template_parts(starting) != template_parts(target)
    source_records = source_slide_records(starting)
    assert len(source_records) == 3

    original_operations = load(root / "spec-v001.json")["operations"]
    assert len(original_operations) == 3 and all(item["op"] == "add_slide" for item in original_operations)
    base_plan = {
        "source_pdf": {"role": "source_pdf"}, "base_deck": {"role": "template"},
        "official": official(), "reason": "Migrate three source-page identities from the old deck into the distinct empty target template.",
        "font_policy": {"font_family": None, "title_pt": 30, "body_pt": 20, "caption_pt": 18},
        "allowed_regions": [], "uncertainty": ["Synthetic migration identity only; scientific content remains PDF-evidence bound."],
        "operations": copy.deepcopy(original_operations),
        "adaptation": {
            "source_starting_deck": {"role": "starting_deck"}, "target_template": {"role": "template"},
            "page_map": [{"source_slide_index": index, "target_slide_index": index,
                          "reason": "Migrate source page %d identity to target page %d." % (index, index)}
                         for index in (1, 2, 3)],
            "excluded_source_slides": [],
        },
    }
    output = agent / "adapted-main"
    results = []

    # 1. Full positive migration: prepare fills real source hashes, target is the
    # base, three add-only operations generate three pages, and both integrated
    # and standalone format audits pass against real current inputs.
    _, spec1_path, mapping1_path = prepare("v001-adaptation", base_plan, output)
    spec1, mapping1 = load(spec1_path), load(mapping1_path)
    adaptation1 = spec1["adaptation"]
    assert spec1["base_deck"] == str(target.resolve()) and spec1["base_deck_sha256"] == original_hashes["target"]
    assert adaptation1["source_starting_deck"] == {"path": str(starting.resolve()), "sha256": original_hashes["starting"]}
    assert adaptation1["target_template"] == {"path": str(target.resolve()), "sha256": original_hashes["target"]}
    assert adaptation1["coverage"]["source_coverage_complete"] is True
    assert adaptation1["coverage"]["covered_source_slide_indices"] == [1, 2, 3]
    assert adaptation1["coverage"]["unmapped_target_slide_indices"] == []
    assert [item["source_text_sha256"] for item in adaptation1["page_map"]] == [item["source_text_sha256"] for item in source_records]
    assert "does not assert" in adaptation1["identity_scope"]
    assert mapping1["adaptation"]["source_starting_deck"]["selected"]["sha256"] == original_hashes["starting"]
    assert mapping1["adaptation"]["target_template"]["selected"]["sha256"] == original_hashes["target"]
    assert mapping1["adaptation"]["base_target_identity"]["matches_target_on_first_revision"] is True
    cli("revise-v001-adaptation", RES / "revise_deck.py", "--spec", spec1_path, "--out", output)
    assert load(output / "revision.json")["adaptation"] == adaptation1
    assert load(output / "result.json")["adaptation"] == adaptation1
    verify("fresh-verify-v001-adaptation", output)
    verification1 = load(output / "verification.json")
    format1 = load(output / "format-report.json")
    assert verification1["status"] == "passed" and format1["all_pass"]
    assert check(format1, "adaptation")["pass"] and check(format1, "adaptation")["measured"]["coverage"]["source_coverage_complete"]
    independent1 = standalone("independent-format-v001-adaptation", output, agent / "v001-independent-format.json")
    assert independent1["checks"] == format1["checks"]
    revision1 = load(output / "revision.json")
    assert revision1["source"]["base_deck"] == str(target.resolve())
    assert revision1["source"]["base_deck_sha256"] == original_hashes["target"]
    assert load(output / "history.json")["entries"][0]["base_deck_sha256"] == original_hashes["target"]
    assert load(output / "result.json")["adaptation"] == adaptation1
    with zipfile.ZipFile(target) as expected, zipfile.ZipFile(output / "presentation.pptx") as actual:
        protected_names = [name for name in expected.namelist()
                           if name.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/"))]
        assert protected_names
        for name in protected_names:
            assert actual.read(name) == expected.read(name), name
    assert template_parts(output / "presentation.pptx") == template_parts(target)
    assert template_parts(output / "presentation.pptx") != template_parts(starting)
    archive_dir = agent / "archived-sources"
    cli("archive-adaptation-sources", RES / "archive_sources.py", "--inventory", inventory_dir, "--out", archive_dir)
    archived = load(archive_dir / "manifest.json")["sources"]
    for role, path in (("starting", starting), ("target", target)):
        item = next(entry for entry in archived if Path(entry["original_path"]) == path.resolve())
        assert (archive_dir / item["copied_relative_path"]).read_bytes() == path.read_bytes()
        assert item["original_sha256"] == item["copied_sha256"] == original_hashes[role]
    for role, path in (("source_pdf", source_pdf), ("starting", starting), ("target", target)):
        assert hashlib.sha256(path.read_bytes()).hexdigest() == original_hashes[role]
    results.append({"name": "old 3-page source to distinct empty target: complete map, real revise/fresh verify/audit, exact target parts and archived bytes",
                    "kind": "positive", "passed": True, "spec": str(spec1_path), "mapping": str(mapping1_path),
                    "verification": str(output / "verification.json"), "format_report": str(agent / "v001-independent-format.json"),
                    "source_text_sha256": [item["source_text_sha256"] for item in adaptation1["page_map"]],
                    "target_protected_part_count": len(template_parts(target)), "archive_manifest": str(archive_dir / "manifest.json")})

    # 2. A later local plan omits adaptation.  prepare/revise inherit the exact
    # validated value, and a fresh standalone audit recomputes it independently.
    current_target = target_shape(output / "presentation.pptx", 2)
    plan2 = {"source_pdf": {"role": "source_pdf"}, "base_deck": str((output / "presentation.pptx").resolve()),
             "official": official(), "reason": "Local slide-two revision with adaptation deliberately omitted for inheritance.",
             "operations": [{"op": "replace_bullets", "slide_index": 2, "target": current_target,
                             "scientific": True, "evidence": [TEXT80],
                             "claim": "The local migration-lineage revision remains source-bound.",
                             "bullets": ["The observation is 80 ms with a 2.5 °C increase."]}]}
    assert "adaptation" not in plan2
    _, spec2_path, mapping2_path = prepare("v002-inherit-adaptation", plan2, output)
    spec2, mapping2 = load(spec2_path), load(mapping2_path)
    assert spec2["adaptation"] == adaptation1
    assert mapping2["adaptation"]["inheritance"]["mode"] == "inherited_from_current_validated_revision"
    assert mapping2["adaptation"]["source_starting_deck"]["actual_sha256"] == original_hashes["starting"]
    assert mapping2["adaptation"]["target_template"]["actual_sha256"] == original_hashes["target"]
    cli("revise-v002-inherit-adaptation", RES / "revise_deck.py", "--spec", spec2_path, "--out", output)
    verify("fresh-verify-v002-inherit-adaptation", output)
    independent2 = standalone("independent-format-v002-inherit-adaptation", output, agent / "v002-independent-format.json")
    assert load(output / "verification.json")["status"] == "passed"
    assert load(output / "revision.json")["adaptation"] == adaptation1
    assert load(output / "result.json")["adaptation"] == adaptation1
    assert load(output / "versions" / "v002.spec.json")["adaptation"] == adaptation1
    assert independent2["all_pass"] and check(independent2, "adaptation")["measured"]["base_target_identity"]["pass"]
    assert len(load(output / "history.json")["entries"]) == 2
    crosscheck_json = agent / "crosscheck-adapted-python-pptx.json"
    process = subprocess.run([sys.executable, str(SKILL / "tests" / "crosscheck_pptx.py"),
                              "--deck", str(output / "presentation.pptx"), "--base", str(target),
                              "--output-dir", str(output), "--json", str(crosscheck_json)],
                             cwd=str(inputs), stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                             encoding="utf-8", errors="replace", timeout=240)
    if process.returncode != 0:
        raise AssertionError("Adaptation foreign crosscheck failed: " + process.stdout + process.stderr)
    crosscheck = load(crosscheck_json)
    assert crosscheck["status"] == "passed" and crosscheck["history_entries_checked"] == 2
    assert not crosscheck["history_issues"] and not crosscheck["changed_original_protected_parts"]
    results.append({"name": "later local plan without adaptation inherits exact manifest and passes fresh + standalone + foreign audits",
                    "kind": "positive", "passed": True, "spec": str(spec2_path), "mapping": str(mapping2_path),
                    "format_report": str(agent / "v002-independent-format.json"), "crosscheck_report": str(crosscheck_json)})

    # 3. Missing source coverage and duplicate map/exclude are separate real
    # prepare rejections, both without spec or sidecar output.
    negative3 = []
    missing_plan = copy.deepcopy(base_plan)
    missing_plan["adaptation"]["page_map"] = [item for item in missing_plan["adaptation"]["page_map"] if item["source_slide_index"] != 2]
    response, bad_spec, bad_mapping = prepare("negative-missing-source-page", missing_plan, agent / "negative-missing-output", expected=2)
    assert "missing real source slides [2]" in response["stderr"] and not bad_spec.exists() and not bad_mapping.exists()
    negative3.append({"case": "missing source page", "stderr": response["stderr"].strip()})
    duplicate_plan = copy.deepcopy(base_plan)
    duplicate_plan["adaptation"]["excluded_source_slides"] = [{"slide_index": 2, "reason": "Deliberately duplicate the mapped source page."}]
    response, bad_spec, bad_mapping = prepare("negative-duplicate-map-exclude", duplicate_plan, agent / "negative-duplicate-output", expected=2)
    assert "occurs more than once" in response["stderr"] and not bad_spec.exists() and not bad_mapping.exists()
    negative3.append({"case": "duplicate map/exclude", "stderr": response["stderr"].strip()})
    assert load(output / "result.json")["status"] == "passed"
    results.append({"name": "missing real source page and duplicate map/exclude rejected with no spec/mapping output",
                    "kind": "negative", "passed": True, "rejections": negative3})

    # 4. A starting-deck base cannot be paired with a different target template;
    # both prepare and direct revise independently reject the mismatch.
    wrong_base_plan = copy.deepcopy(base_plan)
    wrong_base_plan["base_deck"] = {"role": "starting_deck"}
    response, bad_spec, bad_mapping = prepare("negative-base-not-target", wrong_base_plan, agent / "negative-base-output", expected=2)
    assert "base_deck must equal the resolved target_template" in response["stderr"]
    assert not bad_spec.exists() and not bad_mapping.exists()
    revise_bad_spec = copy.deepcopy(spec1)
    revise_bad_spec["base_deck"] = str(starting.resolve())
    revise_bad_spec["base_deck_sha256"] = original_hashes["starting"]
    revise_bad_path = agent / "specs" / "negative-direct-revise-base-not-target.json"
    dump(revise_bad_path, revise_bad_spec)
    revise_bad_output = agent / "negative-direct-revise-base-output"
    response2 = cli("negative-direct-revise-base-not-target", RES / "revise_deck.py", "--spec", revise_bad_path,
                    "--out", revise_bad_output, expected=2)
    assert "base_deck must equal the resolved target_template" in response2["stderr"]
    assert not (revise_bad_output / "presentation.pptx").exists() and not (revise_bad_output / "history.json").exists()

    # Reproviding identical raw adaptation is accepted; changing even a ledger
    # reason is not.  Direct revise reads the immutable history tip and rejects
    # before changing any current delivery byte.
    reprovided = copy.deepcopy(plan2)
    reprovided["operations"] = []  # avoid reusing the already-consumed v002 shape precondition
    reprovided["reason"] = "Reprovide identical adaptation for an intentionally unchanged lineage revision."
    reprovided["adaptation"] = copy.deepcopy(base_plan["adaptation"])
    _, consistent_path, _ = prepare("v003-reprovided-consistent", reprovided, output)
    assert load(consistent_path)["adaptation"] == adaptation1
    inconsistent = copy.deepcopy(reprovided)
    inconsistent["adaptation"]["page_map"][0]["reason"] = "Deliberately inconsistent with the frozen migration ledger."
    response3, inconsistent_spec, inconsistent_mapping = prepare("v003-reprovided-inconsistent", inconsistent, output, expected=2)
    assert "not identical to the current validated revision" in response3["stderr"]
    assert not inconsistent_spec.exists() and not inconsistent_mapping.exists()
    direct_inconsistent = copy.deepcopy(load(consistent_path))
    direct_inconsistent["adaptation"]["page_map"][0]["reason"] = "Deliberately inconsistent with the frozen migration ledger."
    direct_inconsistent["adaptation"]["coverage"]["source_slides"][0]["ledger_reason"] = "Deliberately inconsistent with the frozen migration ledger."
    direct_inconsistent_path = agent / "specs" / "negative-direct-revise-inconsistent-adaptation.json"
    dump(direct_inconsistent_path, direct_inconsistent)
    watched = [output / "presentation.pptx", output / "history.json", output / "revision.json", output / "revision-spec.json", output / "result.json"]
    before_watched = {path: hashlib.sha256(path.read_bytes()).hexdigest() for path in watched}
    response4 = cli("negative-direct-revise-inconsistent-adaptation", RES / "revise_deck.py",
                    "--spec", direct_inconsistent_path, "--out", output, expected=2)
    assert "adaptation must remain identical to the current validated revision" in response4["stderr"]
    assert before_watched == {path: hashlib.sha256(path.read_bytes()).hexdigest() for path in watched}
    results.append({"name": "target/base mismatch and inconsistent reprovided adaptation rejected; identical reprovided plan remains consistent",
                    "kind": "negative", "passed": True,
                    "prepare_stderr": response["stderr"].strip(), "revise_stderr": response2["stderr"].strip(),
                    "consistent_reprovided_spec": str(consistent_path),
                    "inconsistent_prepare_stderr": response3["stderr"].strip(),
                    "inconsistent_revise_stderr": response4["stderr"].strip()})

    # 5. An Agent-supplied wrong source_text_sha256 is a measured precondition
    # failure.  Test 1 already proves omitted hashes are filled correctly.
    wrong_hash_plan = copy.deepcopy(base_plan)
    wrong_hash_plan["adaptation"]["page_map"][0]["source_text_sha256"] = "0" * 64
    response, bad_spec, bad_mapping = prepare("negative-wrong-source-text-hash", wrong_hash_plan, agent / "negative-hash-output", expected=2)
    assert "source_text_sha256 mismatch" in response["stderr"] and source_records[0]["source_text_sha256"] in response["stderr"]
    assert not bad_spec.exists() and not bad_mapping.exists()
    revise_hash_spec = copy.deepcopy(spec1)
    revise_hash_spec["adaptation"]["page_map"][0]["source_text_sha256"] = "0" * 64
    revise_hash_path = agent / "specs" / "negative-direct-revise-source-text-hash.json"
    dump(revise_hash_path, revise_hash_spec)
    revise_hash_output = agent / "negative-direct-revise-hash-output"
    response2 = cli("negative-direct-revise-source-text-hash", RES / "revise_deck.py", "--spec", revise_hash_path,
                    "--out", revise_hash_output, expected=2)
    assert "source_text_sha256 mismatch" in response2["stderr"]
    assert not (revise_hash_output / "presentation.pptx").exists() and not (revise_hash_output / "history.json").exists()
    assert hashlib.sha256(starting.read_bytes()).hexdigest() == original_hashes["starting"]
    assert hashlib.sha256(target.read_bytes()).hexdigest() == original_hashes["target"]

    # Malformed adaptation metadata becomes a completed failed format report,
    # never an auditor crash or a trusted self-description.
    malformed = copy.deepcopy(load(output / "revision-spec.json"))
    malformed["adaptation"]["source_starting_deck"] = str(starting.resolve())
    malformed_path = agent / "specs" / "negative-malformed-format-adaptation.json"
    malformed_report_path = agent / "negative-malformed-format-adaptation-report.json"
    dump(malformed_path, malformed)
    cli("negative-malformed-format-adaptation", RES / "format_audit.py", "--spec", malformed_path,
        "--deck", output / "presentation.pptx", "--out", output, "--output", malformed_report_path, expected=1)
    malformed_report = load(malformed_report_path)
    assert_check_schema(malformed_report)
    malformed_codes = {item["code"] for item in malformed_report["issues"]}
    assert not check(malformed_report, "adaptation")["pass"]
    assert {"adaptation_source_hash", "adaptation_ledger_recomputation", "adaptation_metadata_mismatch"} <= malformed_codes
    results.append({"name": "wrong source hash rejected by prepare/revise; malformed independent audit yields named issues; correct hashes covered by positive",
                    "kind": "negative", "passed": True, "expected_real_hash": source_records[0]["source_text_sha256"],
                    "prepare_stderr": response["stderr"].strip(), "revise_stderr": response2["stderr"].strip(),
                    "malformed_format_report": str(malformed_report_path), "malformed_format_codes": sorted(malformed_codes)})

    if len(results) != 5:
        raise AssertionError("Adaptation test count drifted without explicit update: %d" % len(results))
    guard_json = agent / "import-guard.json"
    cli("adaptation-import-guard", SKILL / "tests" / "import_guard.py", "--resources", RES, "--json", guard_json)
    guard = load(guard_json)
    assert guard["file_count"] == 18 and guard["status"] == "passed" and not guard["violations"]
    poison = [json.loads(line) for line in (agent / "runtime-import-block.jsonl").read_text(encoding="utf-8").splitlines() if line.strip()]
    for script_name in ("inspect_materials.py", "prepare_spec.py", "revise_deck.py", "verify_revision.py", "format_audit.py", "archive_sources.py"):
        invocations = [entry for entry in poison if Path(entry["argv"][0]).name == script_name]
        assert invocations, script_name + " did not run with import poison"
        assert all({"pptx", "pymupdf", "PIL", "numpy"} <= set(entry["blocked"]) for entry in invocations)

    report = {"schema": "adaptation-selftest/1", "status": "passed", "test_count": len(results),
              "positive_count": sum(item["kind"] == "positive" for item in results),
              "negative_count": sum(item["kind"] == "negative" for item in results),
              "tests": results, "run_directory": str(out), "adapted_output": str(output),
              "actual_measurements": {"source_deck_sha256": original_hashes["starting"],
                                      "target_template_sha256": original_hashes["target"],
                                      "source_text_sha256": [item["source_text_sha256"] for item in source_records],
                                      "history_entries": len(load(output / "history.json")["entries"]),
                                      "foreign_crosscheck_status": crosscheck["status"]},
              "import_guard": str(guard_json), "crosscheck_report": str(crosscheck_json),
              "limitations": ["Page maps bind source identity and target indices; they do not assert unchanged text after authoring or replace PDF scientific-evidence validation.",
                              "Unmapped official target pages are legal when explicit operations author them; source coverage must nevertheless be complete.",
                              "Synthetic real-file tests establish local software behavior, not scientific quality, aesthetics or an official score."],
              "official_score": None}
    dump(agent / "test-report.json", report)
    combined["adaptation_test_count"] = len(results)
    combined["test_count"] += len(results)
    combined["positive_count"] += report["positive_count"]
    combined["negative_count"] += report["negative_count"]
    combined["adaptation_report"] = str(agent / "test-report.json")
    combined["adaptation_crosscheck_report"] = str(crosscheck_json)
    combined["adaptation_ast_guard_report"] = str(guard_json)
    dump(combined_path, combined)
    print(json.dumps({"status": "passed", "adaptation_test_count": len(results),
                      "total_test_count": combined["test_count"], "report": str(agent / "test-report.json"),
                      "combined_report": str(combined_path)}, ensure_ascii=False))
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", required=True, type=Path, help="Directory containing the passed original/helper/format 55-test run")
    args = parser.parse_args()
    run(args.out)


if __name__ == "__main__":
    main()
