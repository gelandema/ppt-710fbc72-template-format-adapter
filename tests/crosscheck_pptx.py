#!/usr/bin/env python3
"""Test-only read-only python-pptx cross-open plus independent OOXML/history audit.

This file is deliberately outside resources/.  It never saves with python-pptx.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
import zipfile
from pathlib import Path

import pptx
from pptx import Presentation

SKILL = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SKILL / "resources"))
from revision_core import load
from revise_deck import protected_parts
from verify_revision import audit_history


def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--deck", required=True, type=Path)
    parser.add_argument("--base", required=True, type=Path)
    parser.add_argument("--output-dir", required=True, type=Path)
    parser.add_argument("--json", required=True, type=Path)
    args = parser.parse_args()
    deck, base, out = args.deck.resolve(), args.base.resolve(), args.output_dir.resolve()
    # Read-only foreign implementation check; no save/replace occurs here.
    foreign = Presentation(str(deck))
    slides = []
    for index, slide in enumerate(foreign.slides, 1):
        slides.append({"slide_index": index, "slide_id": int(slide.slide_id),
                       "layout_partname": str(slide.slide_layout.part.partname),
                       "shape_ids": [int(s.shape_id) for s in slide.shapes],
                       "editable_text_characters": sum(len(s.text) for s in slide.shapes if getattr(s, "has_text_frame", False)),
                       "notes_characters": len(slide.notes_slide.notes_text_frame.text) if slide.has_notes_slide else 0})
    with zipfile.ZipFile(deck) as archive:
        bad_member = archive.testzip()
        names = archive.namelist()
        duplicate_names = sorted({name for name in names if names.count(name) > 1})
    before_protected = protected_parts(base)
    after_protected = protected_parts(deck)
    changed_protected = [name for name, digest in before_protected.items() if after_protected.get(name) != digest]
    issues = []
    spec = load(out / "revision-spec.json")
    history, entries, cache, latest_base = audit_history(out, spec, deck, issues)
    report = {"status": "passed" if not bad_member and not duplicate_names and not changed_protected and not issues else "failed",
              "foreign_reader": "python-pptx " + pptx.__version__, "foreign_open_mode": "read-only; no save",
              "deck": str(deck), "deck_sha256": sha(deck), "slide_count": len(foreign.slides), "slides": slides,
              "zip_crc_bad_member": bad_member, "duplicate_parts": duplicate_names,
              "original_master_layout_theme_notesmaster_count": len(before_protected),
              "changed_original_protected_parts": changed_protected,
              "history_entries_checked": len(entries or []), "history_issues": issues,
              "history_head_chain_hash": (history or {}).get("head_chain_hash"),
              "current_equals_history_tip": bool(entries and sha(deck) == entries[-1]["snapshot_sha256"]),
              "preview_png": str(out / "rendered" / "slide-002.png"),
              "preview_png_sha256": sha(out / "rendered" / "slide-002.png"),
              "scope_note": "Cross-open/render/integrity evidence for the synthetic runtime fixture only; not an official-case score."}
    if not report["current_equals_history_tip"]:
        report["status"] = "failed"
    args.json.parent.mkdir(parents=True, exist_ok=True)
    args.json.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"status": report["status"], "slides": len(foreign.slides),
                      "history_entries": len(entries or []), "issues": issues, "report": str(args.json)}, ensure_ascii=False))
    return 0 if report["status"] == "passed" else 1


if __name__ == "__main__":
    raise SystemExit(main())
