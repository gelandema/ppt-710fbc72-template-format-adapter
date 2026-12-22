#!/usr/bin/env python3
"""Exercise archive_sources/prepare_spec/evidence_search against real CLIs.

Run after tests/selftest.py with the same --out directory.  Test fixtures may use
third-party readers; every production CLI invoked here uses the import poison.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import os
import re
import subprocess
import sys
from pathlib import Path

from pptx import Presentation  # test-only fixture inspection/crosscheck support

SKILL = Path(__file__).resolve().parents[1]
RES = SKILL / "resources"
sys.path.insert(0, str(SKILL / "tests"))
from selftest import FIGURE_EVIDENCE, LIMIT, NOTES3, TEXT80, command, official  # noqa: E402


def load(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def dump(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def body_target(inventory, deck_path, slide_index):
    deck = next(item for item in inventory["presentations"] if Path(item["path"]) == Path(deck_path))
    slide = deck["starting_slides"][slide_index - 1]
    shape = next(item for item in slide["shapes"] if "TITLE" not in item.get("placeholder", {}).get("type", "")
                 and isinstance(item.get("text"), str) and item["text"].strip())
    return {"shape_id": shape["shape_id"], "name": shape["name"]}


def run(out):
    out = out.resolve()
    required = [out / "test-report.json", out / "inventory" / "materials.json",
                out / "inventory" / "source-pages.json", out / "inventory" / "deck-inventory.json",
                out / "synthetic-inputs" / "source.pdf", out / "synthetic-inputs" / "starting-deck.pptx"]
    missing = [str(path) for path in required if not path.is_file()]
    if missing:
        raise AssertionError("Run the original selftest first in this new output directory; missing: %s" % missing)
    original_report = load(out / "test-report.json")
    if original_report.get("test_count") != 27 or original_report.get("status") != "passed":
        raise AssertionError("The prerequisite report is not the real original 27/27 run.")
    agent = out / "agent-tools"
    if agent.exists():
        raise AssertionError("Refusing to overwrite existing helper evidence: " + str(agent))
    logs = agent / "cli-logs"
    logs.mkdir(parents=True)
    os.environ["ACADEMIC_PPT_TEST_BLOCK_LOG"] = str(agent / "runtime-import-block.jsonl")
    root = out / "synthetic-inputs"
    inventory_dir = out / "inventory"
    inventory = load(inventory_dir / "deck-inventory.json")
    source_pdf = root / "source.pdf"
    starting = root / "starting-deck.pptx"
    template = root / "template.pptx"
    results = []
    counter = 0

    def record(name, kind, **details):
        results.append({"name": name, "kind": kind, "passed": True, **details})

    def cli(label, script, *args, expected=0):
        nonlocal counter
        counter += 1
        response = command(script, *args, cwd=root)
        entry = {"label": label, "script": str(script), "args": [str(x) for x in args], **response}
        dump(logs / ("%02d-%s.json" % (counter, label)), entry)
        codes = {expected} if isinstance(expected, int) else set(expected)
        if response["returncode"] not in codes:
            raise AssertionError("%s exit %s not in %s\n%s\n%s" %
                                 (label, response["returncode"], sorted(codes), response["stdout"], response["stderr"]))
        return response

    def prepare_cli(label, plan, spec_name, output_dir, expected=0, custom_inventory=None):
        plan_path = agent / "plans" / (label + ".plan.json")
        dump(plan_path, plan)
        spec_path = agent / "specs" / spec_name
        response = cli(label, RES / "prepare_spec.py", "--plan", plan_path, "--inventory", custom_inventory or inventory_dir,
                       "--output-dir", output_dir, "--out", spec_path, expected=expected)
        return response, spec_path, spec_path.with_suffix(".mapping.json")

    # 1. Archive every real inspected input and independently compare all bytes.
    original_hashes = {entry["path"]: sha(entry["path"]) for entry in load(inventory_dir / "materials.json")["actual_discovered_files"]}
    archive_dir = agent / "sources"
    cli("archive-real", RES / "archive_sources.py", "--inventory", inventory_dir, "--out", archive_dir)
    manifest = load(archive_dir / "manifest.json")
    assert manifest["status"] == "archived" and manifest["archive_complete"] is True
    assert manifest["source_count"] == len(original_hashes)
    for entry in manifest["sources"]:
        original, copied = Path(entry["original_path"]), archive_dir / entry["copied_relative_path"]
        assert original.read_bytes() == copied.read_bytes()
        assert entry["original_sha256"] == entry["copied_sha256"] == sha(original) == sha(copied)
        assert entry["match"] is True and original_hashes[str(original)] == sha(original)
    record("archive exact original bytes + copied/original hashes + unchanged inputs", "positive",
           source_count=manifest["source_count"], manifest=str(archive_dir / "manifest.json"))

    # 2. A duplicate-name real inventory retains both complete files with a hash suffix.
    duplicate = agent / "fixtures" / "duplicate"
    first, second = duplicate / "a" / "shared.pdf", duplicate / "b" / "shared.pdf"
    first.parent.mkdir(parents=True), second.parent.mkdir(parents=True)
    first.write_bytes(source_pdf.read_bytes()), second.write_bytes(source_pdf.read_bytes())
    materials = load(inventory_dir / "materials.json")
    source_pages = load(inventory_dir / "source-pages.json")
    decks = load(inventory_dir / "deck-inventory.json")
    dup_records = [{"path": str(path), "sha256": sha(path), "suffix": ".pdf"} for path in (first, second)]
    dup_materials = copy.deepcopy(materials)
    dup_materials["actual_discovered_files"] = dup_records
    dup_pages = copy.deepcopy(source_pages)
    prototype = source_pages["pdfs"][0]
    dup_pages["pdfs"] = [{**copy.deepcopy(prototype), "path": str(path), "sha256": sha(path)} for path in (first, second)]
    dup_decks = {"presentations": []}
    duplicate_inventory = duplicate / "inventory"
    dump(duplicate_inventory / "materials.json", dup_materials)
    dump(duplicate_inventory / "source-pages.json", dup_pages)
    dump(duplicate_inventory / "deck-inventory.json", dup_decks)
    duplicate_archive = agent / "duplicate-sources"
    cli("archive-duplicate-names", RES / "archive_sources.py", "--inventory", duplicate_inventory, "--out", duplicate_archive)
    dup_manifest = load(duplicate_archive / "manifest.json")
    names = [entry["copied_relative_path"] for entry in dup_manifest["sources"]]
    assert sorted(names)[0] == "shared.pdf" or "shared.pdf" in names
    assert any(re.match(r"shared\.[0-9a-f]{8,}\.pdf$", name) for name in names)
    for entry in dup_manifest["sources"]:
        assert Path(entry["original_path"]).read_bytes() == (duplicate_archive / entry["copied_relative_path"]).read_bytes()
    record("duplicate basenames retained separately with deterministic short-hash name", "positive", copied_names=names)

    # 3/4. Missing and changed sources cannot produce a claimed archive directory.
    missing_inventory = agent / "fixtures" / "missing-inventory"
    missing_materials = copy.deepcopy(dup_materials)
    absent = duplicate / "absent.pdf"
    missing_materials["actual_discovered_files"] = [{"path": str(absent), "sha256": "0" * 64, "suffix": ".pdf"}]
    missing_pages = copy.deepcopy(dup_pages)
    missing_pages["pdfs"] = [{**copy.deepcopy(prototype), "path": str(absent), "sha256": "0" * 64}]
    dump(missing_inventory / "materials.json", missing_materials)
    dump(missing_inventory / "source-pages.json", missing_pages)
    dump(missing_inventory / "deck-inventory.json", {"presentations": []})
    missing_archive = agent / "missing-sources"
    response = cli("archive-missing", RES / "archive_sources.py", "--inventory", missing_inventory, "--out", missing_archive, expected=2)
    assert "missing" in response["stderr"].lower() and not missing_archive.exists()
    record("archive missing original rejected without completed archive", "negative")

    # Change only the disposable duplicate fixture after its inventory was made.
    second.write_bytes(second.read_bytes() + b"hash drift fixture")
    drift_archive = agent / "drift-sources"
    response = cli("archive-hash-drift", RES / "archive_sources.py", "--inventory", duplicate_inventory, "--out", drift_archive, expected=2)
    assert "sha-256" in response["stderr"].lower() and not drift_archive.exists()
    assert (agent / "fixtures" / "duplicate" / "inventory" / "materials.json").is_file()  # rejection evidence remains reviewable
    record("archive inventory/source hash drift rejected without completed archive", "negative")

    # 5. Valid role-based prepare fills only actual current-base preconditions.
    target = body_target(inventory, starting, 2)
    notes = {"transition": "Move into the revised synthetic response without broadening its scope.",
             "emphasis": "Distinguish the reported response and temperature rise from unresolved generalization.",
             "supplemental_evidence": "Review the exact source sentence when checking this local edit."}
    plan1 = {"source_pdf": {"role": "source_pdf"}, "base_deck": {"role": "starting_deck"}, "official": official(),
             "reason": "Synthetic interface test: prepare a source-bound local revision from actual inventory.",
             "font_policy": {"font_family": None, "title_pt": 30, "body_pt": 20, "caption_pt": 18},
             "allowed_regions": [], "uncertainty": ["Synthetic fixture checks software only, not scientific quality."],
             "operations": [{"op": "set_notes", "slide_index": 2, "scientific": False, "evidence": [], "notes": notes},
                            {"op": "replace_bullets", "slide_index": 2, "target": copy.deepcopy(target),
                             "scientific": True, "evidence": [TEXT80],
                             "claim": "The local fixture edit remains bound to the actual source response.",
                             "bullets": ["The observation is 80 ms with a 2.5 °C increase."]}]}
    prepared_main = agent / "prepared-main"
    _, spec1, mapping1 = prepare_cli("prepare-v001", plan1, "v001.spec.json", prepared_main)
    prepared1, resolved1 = load(spec1), load(mapping1)
    assert prepared1["id"] == "v001" and prepared1["parent"] is None
    assert prepared1["case_id"] == "synthetic-evidence-revision"
    assert prepared1["base_deck_sha256"] == sha(starting) and prepared1["source_pdf_sha256"] == sha(source_pdf)
    assert prepared1["operations"][0]["expected_slide_hash"]
    filled = prepared1["operations"][1]["target"]
    for key in ("expected_shape_hash", "expected_text", "expected_bbox_emu"):
        assert key in filled
    assert prepared1["operations"][1]["evidence"] == plan1["operations"][1]["evidence"]
    assert "expected_shape_hash" not in plan1["operations"][1]["target"]  # input plan object was not mutated
    assert resolved1["base_deck"]["actual_sha256"] == sha(starting) and resolved1["source_pdf"]["actual_sha256"] == sha(source_pdf)
    cli("revise-v001", RES / "revise_deck.py", "--spec", spec1, "--out", prepared_main)
    cli("verify-v001", RES / "verify_revision.py", "--spec", prepared_main / "revision-spec.json",
        "--deck", prepared_main / "presentation.pptx", "--out", prepared_main, "--render-mode", "fresh")
    assert load(prepared_main / "verification.json")["status"] == "passed"
    v1_deck_hash = sha(prepared_main / "presentation.pptx")
    record("valid prepare v001 + revise + fresh verify with real slide/shape preconditions", "positive",
           spec=str(spec1), mapping=str(mapping1), deck_sha256=v1_deck_hash)

    # 6. Second plan must join validated history at its actual current bytes.
    target3 = body_target(inventory, starting, 3)
    plan2 = {"source_pdf": {"role": "source_pdf"}, "base_deck": str(prepared_main / "presentation.pptx"),
             "official": official(), "reason": "Synthetic second plan: use the validated history tip only.",
             "allowed_regions": [], "uncertainty": ["History precondition interface test only."],
             "operations": [{"op": "set_notes", "slide_index": 3, "scientific": True, "evidence": [LIMIT], "notes": NOTES3},
                            {"op": "replace_bullets", "slide_index": 3, "target": target3,
                             "scientific": True, "evidence": [LIMIT], "claim": "The fixture result remains explicitly bounded.",
                             "bullets": ["Uncertainty remains 5% in this synthetic condition."]}]}
    _, spec2, mapping2 = prepare_cli("prepare-v002", plan2, "v002.spec.json", prepared_main)
    prepared2, resolved2 = load(spec2), load(mapping2)
    assert prepared2["id"] == "v002" and prepared2["parent"] == "v001"
    assert prepared2["base_deck_sha256"] == v1_deck_hash == sha(prepared_main / "presentation.pptx")
    assert Path(prepared2["base_deck"]) == prepared_main / "presentation.pptx"
    assert resolved2["revision_assignment"] == {"id": "v002", "parent": "v001", "history_tip": "v001",
                                                "history_head_chain_hash": load(prepared_main / "history.json")["entries"][0]["chain_hash"]}
    cli("revise-v002", RES / "revise_deck.py", "--spec", spec2, "--out", prepared_main)
    cli("verify-v002", RES / "verify_revision.py", "--spec", prepared_main / "revision-spec.json",
        "--deck", prepared_main / "presentation.pptx", "--out", prepared_main, "--render-mode", "fresh")
    assert load(prepared_main / "verification.json")["status"] == "passed"
    assert len(load(prepared_main / "history.json")["entries"]) == 2
    record("history second plan auto v002/parent v001/current base + revise + verify", "positive",
           spec=str(spec2), mapping=str(mapping2))

    # 7. A later plan cannot silently revert to a template/old base.
    before_current = sha(prepared_main / "presentation.pptx")
    bad_history_plan = copy.deepcopy(plan2)
    bad_history_plan["base_deck"] = {"role": "template"}
    bad_history_plan["operations"] = []
    response, bad_spec, bad_mapping = prepare_cli("prepare-history-wrong-base", bad_history_plan, "v003-wrong-base.spec.json", prepared_main, expected=2)
    assert "current presentation" in response["stderr"] and not bad_spec.exists() and not bad_mapping.exists()
    assert sha(prepared_main / "presentation.pptx") == before_current
    record("history arbitrary template/old base rejected without changing current deck", "negative")

    # 8. Two actual case-bound starting decks make the role ambiguous even with unique filenames.
    ambiguous_inventory = agent / "fixtures" / "ambiguous-inventory"
    ambiguous_case = agent / "fixtures" / "ambiguous-case.json"
    case = load(root / "case.json")
    case["starting_deck"] = [str(starting), str(root / "body-only-deck.pptx")]
    dump(ambiguous_case, case)
    ambiguous_materials = copy.deepcopy(materials)
    ambiguous_materials["case"] = {"path": str(ambiguous_case), "sha256": sha(ambiguous_case)}
    dump(ambiguous_inventory / "materials.json", ambiguous_materials)
    dump(ambiguous_inventory / "source-pages.json", source_pages)
    dump(ambiguous_inventory / "deck-inventory.json", decks)
    ambiguous_plan = {"source_pdf": {"role": "source_pdf"}, "base_deck": {"role": "starting_deck"}, "official": official(),
                      "reason": "Ambiguous-role rejection fixture.", "operations": []}
    response, ambiguous_spec, ambiguous_mapping = prepare_cli("prepare-ambiguous-role", ambiguous_plan, "ambiguous.spec.json",
                                                              agent / "ambiguous-output", expected=2,
                                                              custom_inventory=ambiguous_inventory)
    assert "2 actual candidates" in response["stderr"] and not ambiguous_spec.exists() and not ambiguous_mapping.exists()
    record("ambiguous role candidates rejected; no basename/role_hint guess", "negative")

    # 9. Real Figure 1 retrieval plus section and number/unit locators.
    figure_response = cli("evidence-figure-1", RES / "evidence_search.py", "--source-pages", inventory_dir / "source-pages.json",
                          "--query", "Figure 1", "--limit", 3)
    figure_result = json.loads(figure_response["stdout"])
    assert figure_result["query_kind"] == "figure" and figure_result["match_count"] >= 1
    figure_hit = next(hit for hit in figure_result["results"] if hit["page"] == 2)
    assert any("Figure 1." in caption for caption in figure_hit["caption_candidates"]["values"])
    assert any("Figure 1" in line["text"] for line in figure_hit["matched_lines"])
    assert figure_hit["word_matches"] and all(len(word["bbox"]) == 4 for word in figure_hit["word_matches"])
    assert {word["text"] for word in figure_hit["word_matches"]} >= {"Figure", "1."}
    assert figure_hit["source_pdf_sha256"] == sha(source_pdf)
    assert "context" in figure_hit and figure_result["query_is_a_scientific_answer"] is False
    figure_out = agent / "figure-1-search.json"
    dump(figure_out, figure_result)  # preserve stdout-parsed evidence verbatim
    section_out = agent / "section-search.json"
    cli("evidence-section", RES / "evidence_search.py", "--source-pages", inventory_dir / "source-pages.json",
        "--query", "section:Results", "--out", section_out)
    section_result = load(section_out)
    assert any(hit["page"] == 2 and "Results" in hit["section_candidates"]["values"] for hit in section_result["results"])
    number_out = agent / "number-search.json"
    cli("evidence-number", RES / "evidence_search.py", "--source-pages", inventory_dir / "source-pages.json",
        "--query", "80 ms", "--out", number_out)
    number_result = load(number_out)
    assert number_result["query_kind"] == "number" and any(hit["page"] == 2 for hit in number_result["results"])
    cli("evidence-limit-reject", RES / "evidence_search.py", "--source-pages", inventory_dir / "source-pages.json",
        "--query", "Figure 1", "--limit", 51, expected=2)
    record("evidence search locates real Figure 1 caption/line/word bbox/context + section/number", "positive",
           figure_result=str(figure_out), section_result=str(section_out), number_result=str(number_out))

    # 10. Missing source/base and every official field are independently rejected.
    required_plan = {"source_pdf": {"role": "source_pdf"}, "base_deck": {"role": "starting_deck"}, "official": official(),
                     "reason": "Required-field rejection fixture.", "operations": []}
    rejection_details = []
    for label, field in [("source_pdf", None), ("base_deck", None), ("official-audience", "audience"),
                         ("official-language", "language"), ("official-time", "time_minutes"), ("official-count", "target_slide_count")]:
        bad = copy.deepcopy(required_plan)
        if field is None:
            del bad[label]
            expected_text = label
        else:
            del bad["official"][field]
            expected_text = "official." + field
        response, spec, mapping = prepare_cli("missing-" + label, bad, "missing-" + label + ".spec.json",
                                              agent / ("missing-" + label + "-output"), expected=2)
        assert expected_text in response["stderr"] and not spec.exists() and not mapping.exists()
        rejection_details.append({"case": label, "returncode": response["returncode"], "expected_text": expected_text})
    record("prepare missing source_pdf/base_deck/all official fields rejected", "negative", cases=rejection_details)

    # 11. Structural index shifts and stale slide hashes are never auto-simulated.
    structural = copy.deepcopy(required_plan)
    structural["operations"] = [{"op": "delete_slide", "slide_index": 1},
                                {"op": "bind_evidence", "slide_index": 1, "target": body_target(inventory, starting, 1),
                                 "scientific": False, "evidence": []}]
    response, _, _ = prepare_cli("prepare-unsafe-structural", structural, "unsafe-structural.spec.json",
                                 agent / "unsafe-structural-output", expected=2)
    assert "single-operation revision" in response["stderr"]
    stale = copy.deepcopy(required_plan)
    stale["allowed_regions"] = [{"slide_index": 2, "name": "source-figure", "rect_in": [.65, 3.0, 8.7, 4.1]}]
    stale["operations"] = [{"op": "insert_figure", "slide_index": 2, "region": "source-figure",
                            "evidence": FIGURE_EVIDENCE, "pdf_bbox": FIGURE_EVIDENCE["source_bbox"]},
                           {"op": "set_notes", "slide_index": 2, "scientific": False, "evidence": [], "notes": notes}]
    response, _, _ = prepare_cli("prepare-stale-slide-hash", stale, "stale-slide.spec.json", agent / "stale-slide-output", expected=2)
    assert "Split revisions" in response["stderr"]
    record("unsafe structural/stale-precondition combinations explicitly rejected", "negative")

    # 12. A nonmatching exact shape target cannot be replaced by arbitrary text.
    wrong_target = copy.deepcopy(required_plan)
    wrong_target["operations"] = [{"op": "replace_text", "slide_index": 1,
                                   "target": {"shape_id": 999999, "name": "not an actual shape"},
                                   "scientific": False, "evidence": [], "text": "Must never land on a guessed shape."}]
    response, wrong_spec, wrong_mapping = prepare_cli("prepare-wrong-target", wrong_target, "wrong-target.spec.json",
                                                      agent / "wrong-target-output", expected=2)
    assert "resolved to 0 shapes" in response["stderr"] and not wrong_spec.exists() and not wrong_mapping.exists()
    record("shape target must resolve exactly one actual current-base shape", "negative")

    # 13. prepare does not insert scientific:false/evidence defaults to bypass revise.
    no_default = copy.deepcopy(required_plan)
    no_default["operations"] = [{"op": "bind_evidence", "slide_index": 1, "target": body_target(inventory, starting, 1)}]
    _, no_default_spec, _ = prepare_cli("prepare-no-scientific-default", no_default, "no-scientific-default.spec.json",
                                        agent / "no-default-output")
    no_default_prepared = load(no_default_spec)
    assert "scientific" not in no_default_prepared["operations"][0] and "evidence" not in no_default_prepared["operations"][0]
    no_default_output = agent / "no-default-output"
    response = cli("revise-no-scientific-default", RES / "revise_deck.py", "--spec", no_default_spec,
                   "--out", no_default_output, expected=2)
    assert "scientific additions/changes need" in response["stderr"]
    assert not (no_default_output / "presentation.pptx").exists() and not (no_default_output / "history.json").exists()
    record("prepare adds no scientific:false/evidence escape; revise still fails closed", "negative")

    # 14. Empty-template generation may batch only add_slide operations and still
    # must reach the official final slide count in the same transaction.
    original_generation = load(root / "spec-v001.json")
    template_plan = {"source_pdf": {"role": "source_pdf"}, "base_deck": {"role": "template"},
                     "official": official(), "reason": "Synthetic empty-template three-slide generation regression.",
                     "font_policy": {"font_family": None, "title_pt": 30, "body_pt": 20, "caption_pt": 18},
                     "allowed_regions": [], "uncertainty": ["Synthetic add-only batch interface test."],
                     "operations": copy.deepcopy(original_generation["operations"])}
    assert len(template_plan["operations"]) == 3
    assert all(operation["op"] == "add_slide" for operation in template_plan["operations"])
    template_output = agent / "template-add-batch-output"
    _, template_spec, template_mapping = prepare_cli("prepare-template-add-batch", template_plan,
                                                     "template-add-batch.spec.json", template_output)
    cli("revise-template-add-batch", RES / "revise_deck.py", "--spec", template_spec, "--out", template_output)
    cli("verify-template-add-batch", RES / "verify_revision.py", "--spec", template_output / "revision-spec.json",
        "--deck", template_output / "presentation.pptx", "--out", template_output, "--render-mode", "fresh")
    assert len(Presentation(str(template_output / "presentation.pptx")).slides) == 3
    assert load(template_output / "verification.json")["status"] == "passed"
    assert load(template_mapping)["operations"][0]["op"] == "add_slide"
    record("empty-template add-only batch generates the official slide count in one real revision", "positive",
           spec=str(template_spec), verification=str(template_output / "verification.json"))

    # 15. Foreign implementation opens the actual two-revision prepared deck read-only.
    crosscheck_json = agent / "crosscheck-python-pptx.json"
    env = os.environ.copy()
    proc = subprocess.run([sys.executable, str(SKILL / "tests" / "crosscheck_pptx.py"),
                           "--deck", str(prepared_main / "presentation.pptx"), "--base", str(starting),
                           "--output-dir", str(prepared_main), "--json", str(crosscheck_json)],
                          cwd=str(root), env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                          text=True, encoding="utf-8", errors="replace", timeout=240)
    dump(logs / "crosscheck-python-pptx.json", {"returncode": proc.returncode, "stdout": proc.stdout, "stderr": proc.stderr})
    if proc.returncode != 0:
        raise AssertionError("crosscheck failed: " + proc.stdout + proc.stderr)
    crosscheck = load(crosscheck_json)
    assert crosscheck["status"] == "passed" and crosscheck["slide_count"] == 3 and crosscheck["history_entries_checked"] == 2
    assert not crosscheck["history_issues"] and not crosscheck["changed_original_protected_parts"]
    record("read-only python-pptx + independent history/package crosscheck of prepared v002", "positive",
           report=str(crosscheck_json))

    # 16. AST coverage includes all helper tools plus the format auditor; every
    # formal helper CLI ran with the third-party import poison.
    guard_json = agent / "import-guard.json"
    cli("import-guard", SKILL / "tests" / "import_guard.py", "--resources", RES, "--json", guard_json)
    guard = load(guard_json)
    names = {entry["file"] for entry in guard["files"]}
    assert {"archive_sources.py", "prepare_spec.py", "evidence_search.py", "format_audit.py", "source_import.py"} <= names
    assert guard["file_count"] == 18 and guard["status"] == "passed" and not guard["violations"]
    poison_entries = [json.loads(line) for line in (agent / "runtime-import-block.jsonl").read_text(encoding="utf-8").splitlines() if line.strip()]
    for script_name in ("archive_sources.py", "prepare_spec.py", "evidence_search.py"):
        invocations = [entry for entry in poison_entries if Path(entry["argv"][0]).name == script_name]
        assert invocations, script_name + " did not execute under import poison"
    assert all(set(("pptx", "pymupdf", "PIL", "numpy")) <= set(entry["blocked"]) for entry in poison_entries)
    record("AST guard covers 18 stdlib/local resources + poison covers every new CLI", "positive",
           guarded_files=guard["file_count"], poisoned_processes=len(poison_entries))

    report = {"status": "passed", "test_count": len(results),
              "positive_count": sum(item["kind"] == "positive" for item in results),
              "negative_count": sum(item["kind"] == "negative" for item in results),
              "tests": results, "prepared_main": str(prepared_main),
              "limitations": ["Synthetic actual-file CLI tests validate interfaces and safety, not scientific quality or official scores.",
                              "Every formal helper invocation used tests/import_block; the foreign reader check is deliberately outside that formal environment."]}
    if len(results) != 16:
        raise AssertionError("Helper test count drifted without explicit report update: %d" % len(results))
    dump(agent / "test-report.json", report)
    combined = {"status": "passed", "original_test_count": original_report["test_count"],
                "new_test_count": report["test_count"], "test_count": original_report["test_count"] + report["test_count"],
                "positive_count": original_report["positive_count"] + report["positive_count"],
                "negative_count": original_report["negative_count"] + report["negative_count"],
                "original_report": str(out / "test-report.json"), "new_report": str(agent / "test-report.json"),
                "crosscheck_report": str(crosscheck_json), "ast_guard_report": str(guard_json),
                "run_directory": str(out), "official_score": None}
    dump(out / "full-suite-report.json", combined)
    print(json.dumps({"status": "passed", "new_test_count": report["test_count"],
                      "total_test_count": combined["test_count"], "report": str(agent / "test-report.json"),
                      "combined_report": str(out / "full-suite-report.json")}, ensure_ascii=False))
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", required=True, type=Path, help="New stdlib run directory already containing the original 27-test report.")
    args = parser.parse_args()
    run(args.out)


if __name__ == "__main__":
    main_cli = main
    main()
