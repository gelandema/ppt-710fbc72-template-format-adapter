#!/usr/bin/env python3
"""Real non-pass probes with an empty PATH and poisoned optional Python imports."""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path


def dump(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def load(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--inputs", required=True, type=Path)
    parser.add_argument("--verified", required=True, type=Path)
    parser.add_argument("--out", required=True, type=Path)
    args = parser.parse_args()
    skill = Path(__file__).resolve().parents[1]
    resources = skill / "resources"
    inputs, verified, out = args.inputs.resolve(), args.verified.resolve(), args.out.resolve()
    if out.exists():
        raise SystemExit("Refusing to overwrite existing probe output: %s" % out)
    out.mkdir(parents=True)
    empty_path = out / "empty-PATH"
    empty_path.mkdir()
    env = os.environ.copy()
    env["PATH"] = str(empty_path)
    env["PYTHONPATH"] = str(skill / "tests" / "import_block") + (os.pathsep + env["PYTHONPATH"] if env.get("PYTHONPATH") else "")
    env["PYTHONNOUSERSITE"] = "1"
    env["ACADEMIC_PPT_TEST_BLOCK_LOG"] = str(out / "runtime-import-block.jsonl")
    for key in ("SOFFICE", "LIBREOFFICE_PROGRAM", "LIBREOFFICE_HOME"):
        env.pop(key, None)
    calls = []

    def run(name, argv, expected):
        proc = subprocess.run([sys.executable, *[str(x) for x in argv]], cwd=str(inputs), env=env,
                              stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=240)
        record = {"name": name, "argv": [str(x) for x in argv], "expected_exit": expected,
                  "actual_exit": proc.returncode, "stdout": proc.stdout.decode("utf-8", "replace"),
                  "stderr": proc.stderr.decode("utf-8", "replace")}
        record["exit_as_expected"] = proc.returncode == expected
        calls.append(record)
        return record

    inspection = run("missing-Poppler inspection is partial",
                     [resources / "inspect_materials.py", "--case", inputs / "case.json", "--task", inputs / "task.md",
                      "--input-dir", inputs, "--out", out / "inspection"], 2)
    inspection_status = load(out / "inspection" / "inspection.json")
    revision = run("missing-Poppler revision rejected before commit",
                   [resources / "revise_deck.py", "--spec", inputs / "spec-v001.json", "--out", out / "revision"], 2)
    revision_has_committed_artifacts = any((out / "revision" / name).exists() for name in ("presentation.pptx", "history.json", "revision.json"))
    copied = out / "verified-copy"
    shutil.copytree(verified, copied)
    verification = run("missing-tools independent verification is non-pass",
                       [resources / "verify_revision.py", "--spec", copied / "revision-spec.json", "--deck", copied / "presentation.pptx",
                        "--out", copied, "--render-mode", "fresh"], 1)
    verification_report = load(copied / "verification.json")
    codes = [x["code"] for x in verification_report["issues"]]
    checks = {
        "all_real_exit_codes_as_expected": all(x["exit_as_expected"] for x in calls),
        "inspection_partial": inspection_status["status"] == "partial",
        "revision_did_not_commit": not revision_has_committed_artifacts,
        "source_pdf_reopen_recorded": "source_pdf_reopen" in codes,
        "verification_failed_not_passed": verification_report["status"] == "failed",
        "renderer_missing_or_explicit_render_failure_recorded": any(x in codes for x in ("renderer_missing", "render_pdf_missing", "rendered_pdf_open")),
        "third_party_block_log_exists": (out / "runtime-import-block.jsonl").is_file(),
    }
    report = {"status": "passed" if all(checks.values()) else "failed", "scenario": "PATH points to an empty directory; optional Python imports blocked",
              "checks": checks, "calls": calls, "inspection_status": inspection_status["status"],
              "verification_status": verification_report["status"], "verification_issue_codes": codes,
              "note": "This probe intentionally expects non-pass; it is not a failed hidden-case or a benchmark score."}
    dump(out / "tool-failure-report.json", report)
    print(json.dumps({"status": report["status"], "checks": checks, "report": str(out / "tool-failure-report.json")}, ensure_ascii=False))
    return 0 if report["status"] == "passed" else 1


if __name__ == "__main__":
    raise SystemExit(main())
