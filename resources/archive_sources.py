#!/usr/bin/env python3
"""Archive the exact PDF/deck inputs recorded by inspect_materials.py.

The archive is committed as a new directory only after every original and copied
SHA-256 matches.  Existing output directories are never replaced.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import shutil
import sys
import tempfile
from pathlib import Path

from revision_core import dump, load


PDF_DECK_SUFFIXES = {".pdf", ".pptx", ".pptm", ".potx", ".potm", ".ppt", ".pot"}


class ArchiveError(ValueError):
    """An inventory, source-identity, or output safety rejection."""


def file_sha256(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def path_key(path):
    return os.path.normcase(str(Path(path).resolve()))


def inventory_records(inventory):
    required = ("materials.json", "source-pages.json", "deck-inventory.json")
    documents = {}
    for name in required:
        path = inventory / name
        if not path.is_file():
            raise ArchiveError("Missing real inspection file: " + str(path))
        documents[name] = load(path)
    records = {}

    def add(raw, kind, origin):
        if not isinstance(raw, dict) or not raw.get("path") or not raw.get("sha256"):
            raise ArchiveError("%s contains a file record without path/sha256." % origin)
        path = Path(raw["path"])
        if not path.is_absolute():
            raise ArchiveError("Inventory paths must be exact absolute original paths: %r" % raw["path"])
        path = path.resolve()
        expected = str(raw["sha256"]).lower()
        if len(expected) != 64 or any(c not in "0123456789abcdef" for c in expected):
            raise ArchiveError("Invalid inventory SHA-256 for " + str(path))
        if path.suffix.lower() not in PDF_DECK_SUFFIXES:
            raise ArchiveError("Refusing to archive a non-PDF/deck discovery as a source: " + str(path))
        key = path_key(path)
        record = records.setdefault(key, {"path": path, "sha256": expected, "kinds": set(), "origins": set()})
        if record["sha256"] != expected:
            raise ArchiveError("Conflicting inventory hashes for " + str(path))
        record["kinds"].add(kind)
        record["origins"].add(origin)

    materials = documents["materials.json"]
    discovered = materials.get("actual_discovered_files")
    if not isinstance(discovered, list):
        raise ArchiveError("materials.json actual_discovered_files must be an array.")
    for raw in discovered:
        suffix = str(raw.get("suffix", "")).lower()
        kind = "pdf" if suffix == ".pdf" else "deck"
        add(raw, kind, "materials.actual_discovered_files")
    pdfs = documents["source-pages.json"].get("pdfs")
    decks = documents["deck-inventory.json"].get("presentations")
    if not isinstance(pdfs, list) or not isinstance(decks, list):
        raise ArchiveError("source-pages/deck-inventory must contain real file arrays.")
    for raw in pdfs:
        add(raw, "pdf", "source-pages.pdfs")
    for raw in decks:
        add(raw, "deck", "deck-inventory.presentations")
    if not records:
        raise ArchiveError("The inspection contains no actual PDF/deck inputs; no archive was claimed.")
    return documents, records


def unique_name(original, expected_hash, used):
    name = original.name
    if name.casefold() not in used:
        used.add(name.casefold())
        return name
    # Retain the original basename and extension while making collisions
    # deterministic and reviewable.  Extend only if the short name also clashes.
    for length in (8, 12, 16, 64):
        candidate = "%s.%s%s" % (original.stem, expected_hash[:length], original.suffix)
        if candidate.casefold() not in used:
            used.add(candidate.casefold())
            return candidate
    raise ArchiveError("Could not allocate a collision-free archive name for " + str(original))


def archive(inventory, out):
    inventory = inventory.resolve()
    out = out.resolve()
    if not inventory.is_dir():
        raise ArchiveError("Inspection directory does not exist: " + str(inventory))
    if out.exists():
        raise ArchiveError("Archive output already exists; refusing to replace or augment it: " + str(out))
    documents, records = inventory_records(inventory)
    ordered = sorted(records.values(), key=lambda item: str(item["path"]).casefold())

    # Validate every source before creating even a staging archive.  This also
    # ensures missing/changing inputs cannot be represented as archived bytes.
    original_sizes = {}
    for record in ordered:
        path = record["path"]
        if not path.is_file():
            raise ArchiveError("Original input is missing; archive failed: " + str(path))
        actual = file_sha256(path)
        if actual != record["sha256"]:
            raise ArchiveError("Original input SHA-256 changed since inspection; archive failed: " + str(path))
        original_sizes[path_key(path)] = path.stat().st_size

    out.parent.mkdir(parents=True, exist_ok=True)
    staging = Path(tempfile.mkdtemp(prefix=out.name + ".staging-", dir=str(out.parent)))
    committed = False
    try:
        used, entries = set(), []
        for record in ordered:
            source = record["path"]
            copied_name = unique_name(source, record["sha256"], used)
            destination = staging / copied_name
            shutil.copyfile(source, destination)
            copied_hash = file_sha256(destination)
            original_after = file_sha256(source)
            match = copied_hash == record["sha256"] and original_after == record["sha256"]
            if not match:
                raise ArchiveError("Source/copy hash mismatch; archive is not valid: " + str(source))
            if source.stat().st_size != original_sizes[path_key(source)] or destination.stat().st_size != source.stat().st_size:
                raise ArchiveError("Source/copy byte count mismatch; archive is not valid: " + str(source))
            relative = destination.relative_to(staging).as_posix()
            entries.append({
                "original_path": str(source),
                "original_name": source.name,
                "original_sha256": record["sha256"],
                "copied_relative_path": relative,
                "copied_sha256": copied_hash,
                "bytes": destination.stat().st_size,
                "match": True,
                "kinds": sorted(record["kinds"]),
                "inventory_origins": sorted(record["origins"]),
            })
        # A second full pass detects source mutation while later files copied.
        for record in ordered:
            if not record["path"].is_file() or file_sha256(record["path"]) != record["sha256"]:
                raise ArchiveError("An original changed during archiving; no completed archive was committed.")
        manifest = {
            "schema": "academic-ppt-source-archive/1",
            "status": "archived",
            "archive_complete": True,
            "inventory_dir": str(inventory),
            "inventory_sha256": {name: file_sha256(inventory / name) for name in sorted(documents)},
            "source_count": len(entries),
            "pdf_count": sum("pdf" in entry["kinds"] for entry in entries),
            "deck_count": sum("deck" in entry["kinds"] for entry in entries),
            "sources": entries,
            "integrity_rule": "Every original_path/original_sha256 and copied_relative_path/copied_sha256 pair match; inputs were read only.",
        }
        dump(staging / "manifest.json", manifest)
        os.replace(staging, out)
        committed = True
    finally:
        if not committed:
            shutil.rmtree(staging, ignore_errors=True)
    return load(out / "manifest.json")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--inventory", required=True, type=Path, help="Inspection directory containing materials/source-pages/deck-inventory JSON.")
    parser.add_argument("--out", required=True, type=Path, help="New archive directory, for example OUTPUT/sources.")
    args = parser.parse_args()
    try:
        manifest = archive(args.inventory, args.out)
        print(json.dumps({"status": "archived", "source_count": manifest["source_count"],
                          "manifest": str(args.out.resolve() / "manifest.json")}, ensure_ascii=False))
        return 0
    except (ArchiveError, json.JSONDecodeError, OSError) as exc:
        print("ARCHIVE REJECTED; NO COMPLETED ARCHIVE CLAIMED: " + str(exc), file=sys.stderr)
        return 2
    except Exception as exc:
        print("ARCHIVE FAILED; NO COMPLETED ARCHIVE CLAIMED: " + str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
