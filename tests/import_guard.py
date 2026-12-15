#!/usr/bin/env python3
"""AST proof that every production resource imports stdlib/local modules only."""
from __future__ import annotations

import argparse
import ast
import hashlib
import json
import sys
from pathlib import Path

BANNED = {"pymupdf", "fitz", "lxml", "pptx", "PIL", "numpy", "matplotlib", "pip"}


def inspect_tree(resources):
    resources = resources.resolve()
    files = sorted(resources.glob("*.py"))
    local = {p.stem for p in files}
    allowed = set(sys.stdlib_module_names) | local | {"__future__"}
    violations, records, imports = [], [], {}
    for path in files:
        source = path.read_text(encoding="utf-8")
        try:
            tree = ast.parse(source, filename=str(path))
        except SyntaxError as exc:
            violations.append({"file": path.name, "error": str(exc)})
            continue
        found = set()
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                names = [alias.name for alias in node.names]
            elif isinstance(node, ast.ImportFrom):
                if node.level:
                    names = [node.module or ""]
                else:
                    names = [node.module or ""]
            else:
                continue
            for name in names:
                root = name.split(".", 1)[0]
                found.add(name)
                if root not in allowed or root in BANNED:
                    violations.append({"file": path.name, "line": node.lineno, "import": name,
                                       "reason": "not stdlib/local or explicitly banned"})
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "__import__":
                if node.args and isinstance(node.args[0], ast.Constant) and isinstance(node.args[0].value, str):
                    name = node.args[0].value
                    found.add(name)
                    if name.split(".", 1)[0] not in allowed:
                        violations.append({"file": path.name, "line": node.lineno, "dynamic_import": name})
        imports[path.name] = sorted(found)
        records.append({"file": path.name, "sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
                        "bytes": len(path.read_bytes())})
    pip_constructs = []
    for path in files:
        tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
        for node in ast.walk(tree):
            if isinstance(node, ast.Constant) and isinstance(node.value, str):
                if node.value.strip().lower() in {"pip", "pip3", "ensurepip"}:
                    pip_constructs.append({"file": path.name, "line": node.lineno, "value": node.value})
    violations.extend({"reason": "pip/ensurepip execution token", **x} for x in pip_constructs)
    report = {"status": "passed" if not violations and files else "failed",
              "resources": str(resources), "file_count": len(files), "files": records,
              "allowed_stdlib_and_local_only": True, "banned_roots": sorted(BANNED),
              "imports": imports, "violations": violations}
    if not files:
        report["violations"].append({"reason": "no resource scripts discovered"})
    return report


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--resources", required=True, type=Path)
    parser.add_argument("--json", required=True, type=Path)
    args = parser.parse_args()
    report = inspect_tree(args.resources)
    args.json.parent.mkdir(parents=True, exist_ok=True)
    args.json.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"status": report["status"], "file_count": report["file_count"],
                      "violations": report["violations"], "report": str(args.json)}, ensure_ascii=False))
    return 0 if report["status"] == "passed" else 1


if __name__ == "__main__":
    raise SystemExit(main())
