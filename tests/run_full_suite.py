#!/usr/bin/env python3
"""Run 27 original + 16 helper + 12 format + 5 adaptation + 6 geometry tests freshly."""
from __future__ import annotations

import argparse
import json
import subprocess
import sys
from pathlib import Path


SKILL = Path(__file__).resolve().parents[1]


def dump(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def load(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def invoke(out, label, argv, timeout):
    process = subprocess.run([sys.executable, *map(str, argv)], cwd=str(SKILL),
                             stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                             text=True, encoding="utf-8", errors="replace", timeout=timeout)
    stdout_log = out / (label + ".stdout.log")
    stderr_log = out / (label + ".stderr.log")
    stdout_log.write_text(process.stdout, encoding="utf-8")
    stderr_log.write_text(process.stderr, encoding="utf-8")
    return {"label": label, "argv": [sys.executable, *map(str, argv)],
            "returncode": process.returncode, "stdout_log": str(stdout_log), "stderr_log": str(stderr_log)}


def run(out):
    out = out.resolve()
    if out.exists():
        raise ValueError("Refusing to overwrite test evidence; choose a new --out directory: " + str(out))
    out.mkdir(parents=True)
    processes = []
    current = invoke(out, "original-selftest", [SKILL / "tests" / "selftest.py", "--out", out], 1200)
    processes.append(current)
    if current["returncode"] == 0:
        current = invoke(out, "helper-selftest", [SKILL / "tests" / "helper_selftest.py", "--out", out], 900)
        processes.append(current)
    if current["returncode"] == 0:
        current = invoke(out, "format-selftest", [SKILL / "tests" / "format_selftest.py", "--out", out], 1200)
        processes.append(current)
    if current["returncode"] == 0:
        current = invoke(out, "adaptation-selftest", [SKILL / "tests" / "adaptation_selftest.py", "--out", out], 1200)
        processes.append(current)
    if current["returncode"] == 0:
        current = invoke(out, "geometry-selftest", [SKILL / "tests" / "geometry_selftest.py", "--out", out], 1200)
        processes.append(current)
    if current["returncode"] == 0:
        current = invoke(out, "crosscheck-original-main", [SKILL / "tests" / "crosscheck_pptx.py",
                         "--deck", out / "main" / "presentation.pptx", "--base", out / "synthetic-inputs" / "template.pptx",
                         "--output-dir", out / "main", "--json", out / "crosscheck-main-python-pptx.json"], 240)
        processes.append(current)
    status = "passed" if len(processes) == 6 and all(process["returncode"] == 0 for process in processes) else "failed"
    report = {"schema": "academic-ppt-suite-execution/1", "status": status, "processes": processes,
              "counts": load(out / "full-suite-report.json") if (out / "full-suite-report.json").is_file() else None,
              "official_score": None}
    dump(out / "suite-execution.json", report)
    if status == "passed":
        combined = load(out / "full-suite-report.json")
        combined["execution_report"] = str(out / "suite-execution.json")
        combined["original_main_crosscheck_report"] = str(out / "crosscheck-main-python-pptx.json")
        dump(out / "full-suite-report.json", combined)
    print(json.dumps({"status": status, "process_returncodes": [p["returncode"] for p in processes],
                      "execution_report": str(out / "suite-execution.json")}, ensure_ascii=False))
    return 0 if status == "passed" else 1


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", required=True, type=Path, help="New output directory; existing directories are refused.")
    args = parser.parse_args()
    try:
        return run(args.out)
    except Exception as exc:
        print("FULL SUITE FAILED TO COMPLETE: " + str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
