#!/usr/bin/env python3
"""Inventory actual Harbor case/task/PDF/PPTX inputs; never assume source content."""
import argparse
import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path, PureWindowsPath

from pdf_tools import PDFDocument, tool_inventory
from revision_core import deck_semantics, dump, load, notes_text, object_hash, open_presentation, sha, slide_precondition_hash

PDF_EXT = {".pdf"}
PPT_EXT = {".pptx", ".pptm", ".potx", ".potm", ".ppt", ".pot"}
CAPTION = re.compile(r"^\s*(?:fig(?:ure)?\.?|table|图|表)\s*[SIVX0-9]+[\s\.:：\-]?", re.I)
SECTION = re.compile(r"^\s*(?:\d+(?:\.\d+)*\.?\s+)?(?:abstract|introduction|background|methods?|methodology|results?|discussion|conclusions?|limitations?|references|摘要|引言|方法|结果|讨论|结论|局限)\s*$", re.I)


def walk_strings(value):
    if isinstance(value, dict):
        for child in value.values():
            yield from walk_strings(child)
    elif isinstance(value, list):
        for child in value:
            yield from walk_strings(child)
    elif isinstance(value, str):
        yield value


def candidate(text, bases):
    raw = text.strip().strip("\"'")
    if "\\" in raw and not Path(raw).exists():
        raw = str(PureWindowsPath(raw))
    path = Path(raw)
    choices = [path] if path.is_absolute() else [base / path for base in bases]
    for item in choices:
        try:
            if item.is_file() and item.suffix.lower() in PDF_EXT | PPT_EXT:
                return item.resolve()
        except OSError:
            pass
    return None


def discover(case_path, input_dir):
    case = load(case_path)
    root = input_dir.resolve() if input_dir else case_path.parent.resolve()
    bases = [case_path.parent.resolve(), root, Path.cwd().resolve()]
    found = {}
    for text in walk_strings(case):
        item = candidate(text, bases)
        if item:
            found[str(item)] = item
    try:
        for item in root.rglob("*"):
            try:
                if item.is_file() and not item.is_symlink() and item.suffix.lower() in PDF_EXT | PPT_EXT:
                    found[str(item.resolve())] = item.resolve()
            except OSError:
                pass
    except OSError:
        pass
    return case, root, sorted(found.values(), key=lambda p: str(p).lower())


def text_blocks(page):
    records = []
    for block in page.get_text("dict").get("blocks", []):
        if block.get("type") != 0:
            continue
        lines, sizes = [], []
        for line in block.get("lines", []):
            spans = line.get("spans", [])
            lines.append("".join(span.get("text", "") for span in spans))
            sizes.extend(float(span.get("size", 0)) for span in spans)
        text = "\n".join(lines).strip()
        if text:
            records.append({"bbox": [round(float(x), 3) for x in block["bbox"]], "text": text,
                            "max_font_size": round(max(sizes or [0]), 2)})
    return records


def inspect_pdf(path):
    record = {"path": str(path), "sha256": sha(path), "status": "ok", "errors": [], "pages": [],
              "backend": "system Poppler pdfinfo + pdftotext -layout/-bbox-layout"}
    try:
        doc = PDFDocument(str(path))
        record["encrypted"] = False
        record["page_count"] = len(doc)
        record["pdfinfo_text"] = doc.pdfinfo_pages_text
        for index in range(len(doc)):
            page = doc[index]
            item = {"page": index + 1, "label": page.label,
                    "width_pt": round(page.rect.width, 3), "height_pt": round(page.rect.height, 3),
                    "rotation": page.rotation, "errors": []}
            try:
                item["text"] = doc.page_texts[index]
                item["blocks"] = page.text_blocks()
                # Keep actual Poppler line/word geometry alongside compact text so
                # evidence_search.py can retrieve bounded snippets without
                # reconstructing or estimating word positions.
                positioned_lines = []
                for positioned_block in page.get_text("dict").get("blocks", []):
                    if positioned_block.get("type") != 0:
                        continue
                    for line in positioned_block.get("lines", []):
                        words = [{"text": span.get("text", ""), "bbox": list(span["bbox"])}
                                 for span in line.get("spans", []) if span.get("text", "").strip()]
                        if words:
                            positioned_lines.append({"text": " ".join(word["text"] for word in words),
                                                     "bbox": list(line["bbox"]), "words": words})
                item["lines"] = positioned_lines
                captions, sections = set(), set()
                for block in item["blocks"]:
                    for line in block["text"].splitlines():
                        clean = line.strip()
                        if CAPTION.match(clean):
                            captions.add(clean)
                        if SECTION.match(clean) or (re.match(r"^\d+(?:\.\d+)*\s+\S", clean) and len(clean) < 140):
                            sections.add(clean)
                item["caption_candidates"] = sorted(captions)
                item["section_candidates"] = sorted(sections)
                if not item["text"].strip():
                    item["errors"].append("No extractable text; exact quotes require another reliable source or OCR plus human confirmation.")
            except Exception as exc:
                item["errors"].append(str(exc))
                item.setdefault("text", "")
                item.setdefault("blocks", [])
                record["status"] = "partial"
            record["pages"].append(item)
        chars = sum(len(p.get("text", "").strip()) for p in record["pages"])
        record["text_characters"] = chars
        record["text_status"] = "text_available" if chars and all(p.get("text", "").strip() for p in record["pages"]) else "partial_or_no_text"
        if not chars:
            record["status"] = "unreadable"
            record["errors"].append("No extractable PDF text; evidence validation cannot succeed.")
        doc.close()
    except Exception as exc:
        record.update({"status": "unreadable", "text_status": "failed"})
        record["errors"].append("PDF open/page inventory failed: " + str(exc))
    return record


def package_parts(path):
    parts = {"theme": {}, "masters": {}, "layouts": {}}
    try:
        with zipfile.ZipFile(path) as archive:
            bad = archive.testzip()
            parts["zip_crc_ok"] = bad is None
            for name in archive.namelist():
                digest = hashlib.sha256(archive.read(name)).hexdigest()
                if name.startswith("ppt/theme/") and name.endswith(".xml"):
                    parts["theme"][name] = digest
                elif name.startswith("ppt/slideMasters/") and name.endswith(".xml"):
                    parts["masters"][name] = digest
                elif name.startswith("ppt/slideLayouts/") and name.endswith(".xml"):
                    parts["layouts"][name] = digest
            theme_text = "\n".join(archive.read(name).decode("utf-8", "replace") for name in archive.namelist() if name.startswith("ppt/theme/") and name.endswith(".xml"))
            parts["theme_fonts"] = sorted({x for x in re.findall(r'<a:(?:latin|ea|cs)[^>]*typeface="([^"]+)"', theme_text) if x and not x.startswith("+")})
    except Exception as exc:
        parts["error"] = str(exc)
    return parts


def inspect_deck(path):
    record = {"path": str(path), "sha256": sha(path), "status": "ok", "errors": [],
              "role_hint": "starting_deck" if any(x in path.name.lower() for x in ("start", "draft")) else
                           "template" if any(x in path.name.lower() for x in ("templ", "master", "layout")) else "template_or_starting_deck"}
    try:
        prs = open_presentation(path)
        semantics = deck_semantics(prs)
        record.update({"slide_size_emu": [prs.slide_width, prs.slide_height],
                       "slide_size_inches": [round(prs.slide_width / 914400, 4), round(prs.slide_height / 914400, 4)],
                       "slide_count": len(prs.slides), "master_count": len(prs.slide_masters)})
        layouts, masters = [], []
        for mi, master in enumerate(prs.slide_masters):
            masters.append({"master_index": mi, "partname": str(master.part.partname), "layout_count": len(master.slide_layouts),
                            "footer_shapes": [s.name for s in master.shapes if s.is_placeholder and "FOOTER" in str(s.placeholder_format.type)]})
            for li, layout in enumerate(master.slide_layouts):
                layouts.append({"global_index": len(layouts), "master_index": mi, "layout_index": li, "name": layout.name,
                                "partname": str(layout.part.partname),
                                "placeholders": [{"shape_id": p.shape_id, "name": p.name, "idx": p.placeholder_format.idx,
                                                   "type": str(p.placeholder_format.type), "bbox_emu": [p.left, p.top, p.width, p.height]}
                                                  for p in layout.placeholders]})
        record["masters"], record["layouts"] = masters, layouts
        record["starting_slides"] = semantics["slides"]
        for slide, actual in zip(record["starting_slides"], prs.slides):
            slide["expected_slide_hash"] = slide_precondition_hash(actual)
            slide["notes"] = notes_text(actual)
            slide["footer_shapes"] = [s["name"] for s in slide["shapes"] if s.get("placeholder", {}).get("type", "").find("FOOTER") >= 0]
        run_fonts = sorted({run["font"] for slide in semantics["slides"] for shape in slide["shapes"] for p in shape.get("paragraphs", []) for run in p["runs"] if run.get("font")})
        record["run_fonts"] = run_fonts
        record["package_parts"] = package_parts(path)
        record["all_detected_fonts"] = sorted(set(run_fonts) | set(record["package_parts"].get("theme_fonts", [])))
        record["stable_locating_contract"] = "Use 1-based slide_index plus shape_id and/or exact name; copy expected_shape_hash or expected_text+expected_bbox_emu. For notes/figure/delete/move copy expected_slide_hash."
    except Exception as exc:
        record["status"] = "unreadable"
        record["errors"].append("PPTX open/inventory failed: " + str(exc))
        record["package_parts"] = package_parts(path)
    return record


def inspect(case_path, task_path, input_dir, out):
    case, root, paths = discover(case_path, input_dir)
    pdfs = [inspect_pdf(path) for path in paths if path.suffix.lower() in PDF_EXT]
    decks = [inspect_deck(path) for path in paths if path.suffix.lower() in PPT_EXT]
    task_bytes = task_path.read_bytes()
    task_text = task_bytes.decode("utf-8-sig")
    contract = case.get("output_contract")
    source_inventory = {"case_id": str(case.get("case_id", case.get("id", ""))),
                        "case": {"path": str(case_path), "sha256": sha(case_path)},
                        "task": {"path": str(task_path), "sha256": hashlib.sha256(task_bytes).hexdigest(), "text": task_text},
                        "input_root": str(root), "output_contract": contract,
                        "runtime_tools": {"poppler": tool_inventory()},
                        "interpretation_rule": "Official task/case audience, language, duration, slide count, starting-deck and naming constraints take precedence; this tool does not guess constraints.",
                        "actual_discovered_files": [{"path": str(p), "sha256": sha(p), "suffix": p.suffix.lower()} for p in paths]}
    out.mkdir(parents=True, exist_ok=True)
    dump(out / "materials.json", source_inventory)
    dump(out / "source-pages.json", {"pdfs": pdfs})
    dump(out / "deck-inventory.json", {"presentations": decks})
    status = "ok" if pdfs and decks and all(p["status"] == "ok" for p in pdfs + decks) else "partial"
    warnings = ([] if pdfs else ["No actual PDF discovered."]) + ([] if decks else ["No actual PPTX/POTX discovered."])
    warnings += [p["path"] + ": " + "; ".join(p["errors"]) for p in pdfs + decks if p["status"] != "ok"]
    summary = {"status": status, "case_id": source_inventory["case_id"], "pdf_count": len(pdfs), "deck_count": len(decks),
               "output_contract": contract, "warnings": warnings, "outputs": ["materials.json", "source-pages.json", "deck-inventory.json"]}
    dump(out / "inspection.json", summary)
    print(json.dumps(summary, ensure_ascii=False))
    return summary


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", required=True, type=Path)
    parser.add_argument("--task", required=True, type=Path)
    parser.add_argument("--input-dir", type=Path)
    parser.add_argument("--out", required=True, type=Path)
    args = parser.parse_args()
    try:
        if not args.case.is_file() or not args.task.is_file():
            raise ValueError("Actual case.json and task.md are required.")
        summary = inspect(args.case.resolve(), args.task.resolve(), args.input_dir, args.out.resolve())
        return 0 if summary["status"] == "ok" else 2
    except Exception as exc:
        print("INSPECT FAILED: " + str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
