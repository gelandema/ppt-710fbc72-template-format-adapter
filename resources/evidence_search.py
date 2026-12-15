#!/usr/bin/env python3
"""Compact, geometry-preserving retrieval from real source-pages.json text.

The query is a locator, not a scientific answer.  Results are bounded line
snippets with real PDF-point line/word boxes and nearby context, never a dump of
the complete paper.  New inspections store word boxes directly; older inventories
are reread through Poppler only after their actual PDF hash is verified.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import tempfile
import unicodedata
from pathlib import Path

from pdf_tools import PDFDocument
from revision_core import load


DEFAULT_LIMIT = 10
MAX_LIMIT = 50
MAX_LINE_CHARS = 1000
MAX_CONTEXT_CHARS = 500
MAX_CANDIDATES = 8


class SearchError(ValueError):
    """A safe source inventory or query rejection."""


def file_sha256(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def folded(value):
    text = unicodedata.normalize("NFKC", str(value or "")).replace("\u00ad", "")
    return re.sub(r"\s+", " ", text).strip().casefold()


def compact(value):
    return re.sub(r"\s+", "", folded(value))


def tokens(value):
    return [token for token in re.findall(r"[^\W_]+", folded(value), flags=re.UNICODE) if token]


def contained(needle, haystack):
    """Compact substring search with ASCII token edges (Figure 1 != Figure 10)."""
    needle, haystack = compact(needle), compact(haystack)
    if not needle:
        return False
    start = 0
    while True:
        position = haystack.find(needle, start)
        if position < 0:
            return False
        before = haystack[position - 1] if position else ""
        after = haystack[position + len(needle)] if position + len(needle) < len(haystack) else ""
        left_ok = not (needle[0].isascii() and needle[0].isalnum() and before and before.isalnum())
        right_ok = not (needle[-1].isascii() and needle[-1].isalnum() and after and after.isalnum())
        if left_ok and right_ok:
            return True
        start = position + 1


def query_kind(query):
    stripped = query.strip()
    if re.match(r"^section\s*:\s*\S", stripped, re.I):
        return "section", re.sub(r"^section\s*:\s*", "", stripped, flags=re.I).strip()
    if re.match(r"^(?:fig(?:ure)?\.?)\s*[SIVX0-9]+[\s\.:：-]*", stripped, re.I):
        return "figure", stripped
    if re.match(r"^table\s*[SIVX0-9]+[\s\.:：-]*", stripped, re.I):
        return "table", stripped
    if re.match(r"^[-+]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][-+]?\d+)?(?:\s*[%°A-Za-zµμΩ][\wµμΩ°·*+\-/^\d]*)?$", stripped):
        return "number", stripped
    return "keyword", stripped


def positioned_lines_from_pdf(path, expected_hash, page_count):
    path = Path(path).resolve()
    if not path.is_file() or file_sha256(path) != expected_hash:
        raise SearchError("Older source-pages lacks line/word geometry and the actual PDF is missing or hash-changed: " + str(path))
    doc = PDFDocument(str(path))
    try:
        if len(doc) != page_count:
            raise SearchError("Actual PDF page count differs from source-pages inventory: " + str(path))
        result = []
        for index in range(len(doc)):
            lines = []
            for block in doc[index].get_text("dict").get("blocks", []):
                if block.get("type") != 0:
                    continue
                for line in block.get("lines", []):
                    words = [{"text": span.get("text", ""), "bbox": list(span["bbox"])}
                             for span in line.get("spans", []) if span.get("text", "").strip()]
                    if words:
                        lines.append({"text": " ".join(word["text"] for word in words),
                                      "bbox": list(line["bbox"]), "words": words})
            result.append(lines)
        return result
    finally:
        doc.close()


def validate_line(line, source, page):
    if not isinstance(line, dict) or not isinstance(line.get("text"), str):
        raise SearchError("Invalid positioned line on source page %s." % page)
    bbox = line.get("bbox")
    if not isinstance(bbox, list) or len(bbox) != 4:
        raise SearchError("Missing real line bbox on source page %s." % page)
    words = line.get("words")
    if not isinstance(words, list) or not words:
        raise SearchError("Missing real word boxes on source page %s; regenerate inspection." % page)
    for word in words:
        if not isinstance(word.get("text"), str) or not isinstance(word.get("bbox"), list) or len(word["bbox"]) != 4:
            raise SearchError("Invalid real word bbox on source page %s." % page)
    return line


def bounded_line(line, index, character_limit=MAX_LINE_CHARS):
    text = line["text"]
    return {"line_index": index, "text": text[:character_limit], "truncated": len(text) > character_limit,
            "bbox": line["bbox"]}


def candidate_excerpt(values, limit=MAX_CANDIDATES):
    values = values if isinstance(values, list) else []
    return {"values": values[:limit], "truncated": len(values) > limit, "total": len(values)}


def match_word_records(matched_lines, query_terms):
    records, seen = [], set()
    for line_index, line in matched_lines:
        for word_index, word in enumerate(line["words"]):
            if not any(contained(term, word["text"]) for term in query_terms):
                continue
            key = (line_index, word_index)
            if key in seen:
                continue
            seen.add(key)
            records.append({"line_index": line_index, "word_index": word_index,
                            "text": word["text"], "bbox": word["bbox"]})
    return records


def search_document(source_pages_path, query, limit):
    if not query.strip():
        raise SearchError("Query must be nonempty; an empty query is not a scientific answer.")
    if len(query) > 500:
        raise SearchError("Query is too long; use a figure/table/section label, keyword, or number locator.")
    if not 1 <= limit <= MAX_LIMIT:
        raise SearchError("limit must be between 1 and %d (default %d)." % (MAX_LIMIT, DEFAULT_LIMIT))
    if not source_pages_path.is_file():
        raise SearchError("source-pages.json does not exist: " + str(source_pages_path))
    inventory_hash = file_sha256(source_pages_path)
    data = load(source_pages_path)
    pdfs = data.get("pdfs")
    if not isinstance(pdfs, list) or not pdfs:
        raise SearchError("source-pages.json has no actual PDF records.")
    kind, effective_query = query_kind(query)
    query_terms = tokens(effective_query)
    if not query_terms:
        raise SearchError("Query has no retrievable text/number tokens.")
    hits, sources = [], []
    for pdf_index, pdf in enumerate(pdfs):
        if not isinstance(pdf, dict) or not pdf.get("path") or not pdf.get("sha256") or not isinstance(pdf.get("pages"), list):
            raise SearchError("Invalid PDF record in source-pages.json.")
        source_path = Path(pdf["path"]).resolve()
        source_hash = str(pdf["sha256"]).lower()
        if source_path.is_file() and file_sha256(source_path) != source_hash:
            raise SearchError("Actual source PDF changed since inspection; refusing stale evidence retrieval: " + str(source_path))
        pages = pdf["pages"]
        needs_geometry = any(not isinstance(page.get("lines"), list) or (page.get("text", "").strip() and not page.get("lines"))
                             for page in pages if isinstance(page, dict))
        fallback = positioned_lines_from_pdf(source_path, source_hash, len(pages)) if needs_geometry else None
        source_info = {"pdf_index": pdf_index, "path": str(source_path), "sha256": source_hash,
                       "line_word_geometry": "verified Poppler reread" if fallback is not None else "stored inspect_materials Poppler geometry"}
        sources.append(source_info)
        for page_pos, page in enumerate(pages):
            if not isinstance(page, dict):
                raise SearchError("Invalid page record in source-pages.json.")
            page_number = page.get("page", page_pos + 1)
            raw_lines = fallback[page_pos] if fallback is not None else page.get("lines", [])
            lines = [validate_line(line, source_path, page_number) for line in raw_lines]
            for start in range(len(lines)):
                best = None
                combined_text = ""
                combined_words = []
                for width in (1, 2, 3):
                    end = start + width
                    if end > len(lines):
                        break
                    group = lines[start:end]
                    combined_text = " ".join(line["text"] for line in group)
                    combined_words = [word["text"] for line in group for word in line["words"]]
                    phrase_line = contained(effective_query, group[0]["text"])
                    phrase_group = contained(effective_query, combined_text)
                    phrase_inside_one_member = any(contained(effective_query, line["text"]) for line in group)
                    # If the phrase is already wholly present in one member line,
                    # preceding-line windows are duplicate retrieval hits rather
                    # than a real wrapped-caption match.
                    if width > 1 and phrase_inside_one_member:
                        continue
                    all_group = all(any(contained(term, text) for text in combined_words) for term in query_terms)
                    if phrase_group:
                        rank = 110 - 10 * (width - 1)
                    elif width == 1 and all_group:
                        rank = 75
                    elif all_group:
                        rank = 50 - 5 * (width - 1)
                    else:
                        continue
                    # Prefer the shortest true phrase window and a single-line
                    # token match over a loose multi-line AND match.
                    candidate = {"rank": rank + (1 if phrase_line else 0), "start": start, "end": end,
                                 "pdf_index": pdf_index, "page_pos": page_pos, "page": page_number,
                                 "source_path": str(source_path), "source_hash": source_hash,
                                 "lines": lines, "page_record": page,
                                 "phrase_match": phrase_group}
                    if best is None or (candidate["rank"], -width) > (best["rank"], -(best["end"] - best["start"])):
                        best = candidate
                    if phrase_group:
                        break
                if best is not None:
                    hits.append(best)
    hits.sort(key=lambda hit: (-hit["rank"], hit["pdf_index"], hit["page_pos"], hit["start"], hit["end"]))
    results = []
    for hit in hits[:limit]:
        pdf_index, page_pos = hit["pdf_index"], hit["page_pos"]
        lines, page = hit["lines"], hit["page_record"]
        indexed_group = [(index, lines[index]) for index in range(hit["start"], hit["end"])]
        before = [{"line_index": index, "text": lines[index]["text"][:MAX_CONTEXT_CHARS],
                   "truncated": len(lines[index]["text"]) > MAX_CONTEXT_CHARS, "bbox": lines[index]["bbox"]}
                  for index in range(max(0, hit["start"] - 2), hit["start"])]
        after = [{"line_index": index, "text": lines[index]["text"][:MAX_CONTEXT_CHARS],
                  "truncated": len(lines[index]["text"]) > MAX_CONTEXT_CHARS, "bbox": lines[index]["bbox"]}
                 for index in range(hit["end"], min(len(lines), hit["end"] + 2))]
        results.append({
            "rank": hit["rank"], "phrase_match": hit["phrase_match"],
            "pdf_index": pdf_index, "source_pdf": hit["source_path"], "source_pdf_sha256": hit["source_hash"],
            "page": hit["page"], "label": page.get("label"),
            "matched_lines": [bounded_line(line, index) for index, line in indexed_group],
            "word_matches": match_word_records(indexed_group, query_terms),
            "context": {"before": before, "after": after},
            "caption_candidates": candidate_excerpt(page.get("caption_candidates", [])),
            "section_candidates": candidate_excerpt(page.get("section_candidates", [])),
            "coordinate_system": "PDF points, top-left origin; bbox=[x0,y0,x1,y1]",
        })
    return {
        "schema": "academic-ppt-evidence-search/1",
        "status": "ok",
        "query": query,
        "effective_query": effective_query,
        "query_kind": kind,
        "query_terms": query_terms,
        "query_is_a_scientific_answer": False,
        "scientific_inference": "none; these are source-text locators only and require Agent review",
        "limit": limit,
        "maximum_limit": MAX_LIMIT,
        "source_pages": str(source_pages_path),
        "source_pages_sha256": inventory_hash,
        "sources": sources,
        "match_count": len(results),
        "total_matching_line_groups": len(hits),
        "results": results,
    }


def limit_value(value):
    try:
        parsed = int(value)
    except ValueError:
        raise argparse.ArgumentTypeError("limit must be an integer")
    if not 1 <= parsed <= MAX_LIMIT:
        raise argparse.ArgumentTypeError("limit must be between 1 and %d" % MAX_LIMIT)
    return parsed


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source-pages", required=True, type=Path, help="Real source-pages.json from inspect_materials.py.")
    parser.add_argument("--query", required=True, help="Figure/table label, section:<label>, keyword/phrase, or number/unit to locate.")
    parser.add_argument("--limit", type=limit_value, default=DEFAULT_LIMIT, help="Maximum compact result groups (1–50; default 10).")
    parser.add_argument("--out", type=Path, help="Optional JSON output file; otherwise the full bounded result is stdout JSON.")
    args = parser.parse_args()
    try:
        result = search_document(args.source_pages.resolve(), args.query, args.limit)
        if args.out:
            out = args.out.resolve()
            if out.exists():
                raise SearchError("Refusing to overwrite existing evidence search output: " + str(out))
            out.parent.mkdir(parents=True, exist_ok=True)
            payload = json.dumps(result, ensure_ascii=False, indent=2) + "\n"
            temporary = out.with_name(out.name + ".tmp-%d" % os.getpid())
            try:
                temporary.write_text(payload, encoding="utf-8")
                os.replace(temporary, out)
            finally:
                temporary.unlink(missing_ok=True)
            print(json.dumps({"status": "ok", "match_count": result["match_count"],
                              "total_matching_line_groups": result["total_matching_line_groups"],
                              "out": str(out)}, ensure_ascii=False))
        else:
            print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0
    except (SearchError, json.JSONDecodeError, OSError) as exc:
        print("EVIDENCE SEARCH REJECTED: " + str(exc), file=sys.stderr)
        return 2
    except Exception as exc:
        print("EVIDENCE SEARCH FAILED: " + str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
