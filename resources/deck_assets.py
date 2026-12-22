#!/usr/bin/env python3
"""Extract real embedded picture payloads from an inventoried PPTX/POTX (stdlib only).

The extracted blobs are byte-identical to the OOXML media parts.  They are
runtime working assets used to preserve figures when an existing deck is
re-authored against a distinct target template; they are not prepared answers.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path

from ooxml_deck import NS, ShapeCollection, open_presentation, qn
from revision_core import RevisionError, load, sha


def safe_stem(text):
    keep = [ch if ch.isalnum() or ch in "-_." else "_" for ch in str(text)]
    value = "".join(keep).strip("._")
    return value[:80] or "asset"


def extract(deck_path, out_dir, manifest_path=None, role="starting_deck"):
    deck_path = Path(deck_path).resolve()
    out_dir = Path(out_dir).resolve()
    if not deck_path.is_file():
        raise RevisionError("Deck to extract does not exist: %s" % deck_path)
    prs = open_presentation(deck_path)
    out_dir.mkdir(parents=True, exist_ok=True)
    records = []
    for slide_index, slide in enumerate(prs.slides, 1):
        for shape in slide.shapes:
            chart_ns = "{http://schemas.openxmlformats.org/drawingml/2006/chart}chart"
            chart_node = shape.element.find(".//" + chart_ns)
            if chart_node is not None:
                chart_rid = chart_node.get(qn("r:id"))
                slide_rels = prs.package.rels(slide.partname)
                relation = slide_rels.get(chart_rid)
                if relation is not None:
                    chart_part = slide_rels.target(relation)
                    bbox = list(shape.bbox_emu)
                    source_aspect = (bbox[2] / float(bbox[3])) if bbox[3] else None
                    records.append({
                        "role": role, "asset_type": "chart", "deck_path": str(deck_path),
                        "deck_sha256": sha(deck_path), "slide_index": slide_index,
                        "slide_part": slide.partname, "slide_id": int(slide.slide_id),
                        "shape_id": int(shape.shape_id), "shape_name": shape.name,
                        "chart_part": chart_part, "original_bbox_emu": bbox,
                        "source_aspect_ratio": source_aspect,
                        "aspect_basis": "native chart graphicFrame display bbox",
                    })
                continue
            image = getattr(shape, "image", None) if getattr(shape, "shape_type", None) == 13 else None
            if image is None:
                continue
            try:
                blob = image.blob
                ext = str(image.ext or "png").lower().lstrip(".")
            except Exception:
                continue
            digest = hashlib.sha256(blob).hexdigest()
            try:
                kind, _ = ShapeCollection._image_kind(blob, ext)
            except Exception:
                kind = ext
            dimensions = ShapeCollection.image_dimensions(blob, kind)
            name = "slide-%02d-shape-%s-%s.%s" % (slide_index, int(shape.shape_id), digest[:10], kind)
            path = out_dir / name
            if path.exists() and sha(path) != digest:
                raise RevisionError("Asset destination exists with different bytes: %s" % path)
            path.write_bytes(blob)
            bbox = list(shape.bbox_emu)
            source_aspect = (bbox[2] / float(bbox[3])) if bbox[3] else None
            records.append({
                "role": role, "asset_type": "image", "deck_path": str(deck_path), "deck_sha256": sha(deck_path),
                "slide_index": slide_index, "slide_id": int(slide.slide_id),
                "shape_id": int(shape.shape_id), "shape_name": shape.name,
                "original_bbox_emu": bbox,
                "asset_path": str(path), "sha256": digest, "bytes": len(blob),
                "kind": kind, "pixel_width": dimensions[0] if dimensions else None,
                "pixel_height": dimensions[1] if dimensions else None,
                "source_aspect_ratio": source_aspect,
                "aspect_basis": "actual raster header dimensions" if dimensions else "source shape display bbox (raster header dimensions unavailable)",
            })
    manifest = {"schema": "deck-media-assets/1", "deck_path": str(deck_path),
                "deck_sha256": sha(deck_path), "role": role, "assets": records}
    if manifest_path is None:
        manifest_path = out_dir / "manifest.json"
    manifest_path = Path(manifest_path).resolve()
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return manifest, manifest_path


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--deck", required=True, type=Path)
    parser.add_argument("--out", required=True, type=Path, help="Directory for extracted native media payloads.")
    parser.add_argument("--manifest", type=Path, default=None)
    parser.add_argument("--role", default="starting_deck")
    args = parser.parse_args()
    try:
        manifest, path = extract(args.deck, args.out, args.manifest, args.role)
        print(json.dumps({"status": "extracted", "assets": len(manifest["assets"]),
                          "manifest": str(path), "out": str(args.out.resolve())}, ensure_ascii=False))
        return 0
    except (RevisionError, OSError, ValueError) as exc:
        print("DECK ASSET EXTRACT REJECTED: " + str(exc), file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
