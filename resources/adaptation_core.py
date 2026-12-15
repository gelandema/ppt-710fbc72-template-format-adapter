#!/usr/bin/env python3
"""Hash-bound source-starting-deck to target-template adaptation primitives.

This module validates migration identity and page coverage only.  It never
migrates or rewrites scientific content and never treats source/target text as
post-edit textual equality evidence.
"""
from __future__ import annotations

import os
import re
from pathlib import Path

from ooxml_deck import NS
from revision_core import RevisionError, norm, object_hash, open_presentation, resolve, sha

SCHEMA = "deck-adaptation/1"
COVERAGE_SCHEMA = "deck-adaptation-coverage/1"
TEXT_SCHEMA = "visible-shape-text/1"
SOURCE_TEXT_HASH_ALGORITHM = (
    "SHA-256 of UTF-8 canonical JSON (ensure_ascii=False, sort_keys=True, separators=(',', ':')) for "
    "{'schema':'visible-shape-text/1','texts':[...]}; texts are nonempty, non-hidden text-frame shapes "
    "in actual slide shape order, each NFKC-normalized with soft hyphens removed and whitespace runs "
    "collapsed/trimmed; notes and empty text frames are excluded."
)
IDENTITY_SCOPE = (
    "source_text_sha256 records the actual current source slide's normalized visible-text identity. "
    "It does not assert that migrated or rewritten target text remains identical. Scientific content "
    "continues to require independent validation against the original PDF evidence."
)
RAW_FIELDS = {"source_starting_deck", "target_template", "page_map", "excluded_source_slides"}
CANONICAL_FIELDS = RAW_FIELDS | {"schema", "coverage", "source_text_hash_algorithm", "identity_scope"}
SHA256_RE = re.compile(r"^[0-9a-fA-F]{64}$")


def path_key(path):
    return os.path.normcase(str(Path(path).resolve()))


def _hidden(shape):
    try:
        node = shape.element.find(".//p:cNvPr", NS)
        return node is not None and str(node.get("hidden", "")).strip().lower() in {"1", "true", "on"}
    except Exception:
        return False


def visible_shape_texts(slide):
    """Return normalized visible text-frame values in actual slide shape order."""
    values = []
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False) or _hidden(shape):
            continue
        text = norm(shape.text)
        if text:
            values.append(text)
    return values


def visible_text_sha256(slide):
    return object_hash({"schema": TEXT_SCHEMA, "texts": visible_shape_texts(slide)})


def source_slide_records(source_path):
    """Measure every real source slide; no inventory self-description is trusted."""
    prs = open_presentation(source_path)
    records = []
    for index, slide in enumerate(prs.slides, 1):
        records.append({"slide_index": index, "slide_id": int(slide.slide_id),
                        "visible_text_shape_count": len(visible_shape_texts(slide)),
                        "source_text_sha256": visible_text_sha256(slide)})
    return records


def _required_reason(item, label):
    reason = item.get("reason")
    if not isinstance(reason, str) or not norm(reason):
        raise RevisionError(label + " requires a nonempty Agent-authored reason.")
    return reason.strip()


def _index(value, label):
    if isinstance(value, bool) or not isinstance(value, int) or value < 1:
        raise RevisionError(label + " must be a positive 1-based integer.")
    return value


def canonical_page_ledger(page_map, excluded_source_slides, source_records, target_slide_count):
    """Validate and canonicalize the complete source-page ledger.

    The returned hashes are always recomputed from source_records.  A supplied
    source_text_sha256 is a precondition, never a replacement for measurement.
    """
    if isinstance(target_slide_count, bool) or not isinstance(target_slide_count, int) or target_slide_count < 1:
        raise RevisionError("official.target_slide_count must be a positive integer for adaptation.")
    if not isinstance(page_map, list) or not isinstance(excluded_source_slides, list):
        raise RevisionError("adaptation.page_map and excluded_source_slides must both be explicit arrays (the excluded array may be empty).")
    actual = {item["slide_index"]: item for item in source_records}
    seen_sources = {}
    seen_targets = {}
    mapped = []

    for position, item in enumerate(page_map, 1):
        label = "page_map[%d]" % (position - 1)
        if not isinstance(item, dict) or not {"source_slide_index", "target_slide_index", "reason"} <= set(item):
            raise RevisionError(label + " must contain source_slide_index, target_slide_index and reason.")
        unknown = set(item) - {"source_slide_index", "target_slide_index", "reason", "source_text_sha256"}
        if unknown:
            raise RevisionError(label + " has unsupported fields: " + ", ".join(sorted(unknown)))
        source_index = _index(item["source_slide_index"], label + ".source_slide_index")
        target_index = _index(item["target_slide_index"], label + ".target_slide_index")
        if source_index in seen_sources:
            raise RevisionError("Source slide %d occurs more than once across page_map/excluded_source_slides (%s and %s)." %
                                (source_index, seen_sources[source_index], label))
        if target_index in seen_targets:
            raise RevisionError("Target slide index %d is duplicated in page_map (%s and %s); target indices must be unique." %
                                (target_index, seen_targets[target_index], label))
        if not 1 <= target_index <= target_slide_count:
            raise RevisionError("%s.target_slide_index %d is outside 1..official.target_slide_count (%d)." %
                                (label, target_index, target_slide_count))
        seen_sources[source_index] = label
        seen_targets[target_index] = label
        source = actual.get(source_index)
        if source is None:
            # Keep duplicate/range diagnostics deterministic, then reject the
            # non-real source reference below with the complete coverage diff.
            continue
        actual_hash = source["source_text_sha256"]
        supplied = item.get("source_text_sha256")
        if supplied is not None:
            if not isinstance(supplied, str) or not SHA256_RE.fullmatch(supplied):
                raise RevisionError(label + ".source_text_sha256 must be a 64-character SHA-256 hexadecimal value.")
            if supplied.lower() != actual_hash:
                raise RevisionError("%s.source_text_sha256 mismatch for real source slide %d: supplied %s, measured %s." %
                                    (label, source_index, supplied.lower(), actual_hash))
        mapped.append({"source_slide_index": source_index, "target_slide_index": target_index,
                       "reason": _required_reason(item, label), "source_text_sha256": actual_hash})

    excluded = []
    for position, item in enumerate(excluded_source_slides, 1):
        label = "excluded_source_slides[%d]" % (position - 1)
        if not isinstance(item, dict) or set(item) != {"slide_index", "reason"}:
            raise RevisionError(label + " must contain exactly slide_index and reason.")
        source_index = _index(item["slide_index"], label + ".slide_index")
        if source_index in seen_sources:
            raise RevisionError("Source slide %d occurs more than once across page_map/excluded_source_slides (%s and %s)." %
                                (source_index, seen_sources[source_index], label))
        seen_sources[source_index] = label
        excluded.append({"slide_index": source_index, "reason": _required_reason(item, label)})

    unknown = sorted(set(seen_sources) - set(actual))
    missing = sorted(set(actual) - set(seen_sources))
    if unknown or missing:
        raise RevisionError("Adaptation source coverage is incomplete/incorrect: missing real source slides %s; non-real source slides %s. "
                            "Every real source slide must occur exactly once in page_map or excluded_source_slides." % (missing, unknown))

    mapped.sort(key=lambda item: item["source_slide_index"])
    excluded.sort(key=lambda item: item["slide_index"])
    mapped_by_source = {item["source_slide_index"]: item["target_slide_index"] for item in mapped}
    excluded_indices = {item["slide_index"] for item in excluded}
    source_slides = []
    for source in source_records:
        index = source["slide_index"]
        status = "mapped" if index in mapped_by_source else "excluded"
        source_slides.append({**source, "coverage": status,
                              "target_slide_index": mapped_by_source.get(index),
                              "ledger_reason": next(item["reason"] for item in mapped if item["source_slide_index"] == index)
                              if status == "mapped" else next(item["reason"] for item in excluded if item["slide_index"] == index)})
    target_indices = sorted(mapped_by_source.values())
    coverage = {
        "schema": COVERAGE_SCHEMA,
        "source_slide_count": len(source_records),
        "source_slides": source_slides,
        "covered_source_slide_indices": sorted(actual),
        "mapped_source_slide_indices": sorted(mapped_by_source),
        "excluded_source_slide_indices": sorted(excluded_indices),
        "mapped_target_slide_indices": target_indices,
        "unmapped_target_slide_indices": [index for index in range(1, target_slide_count + 1) if index not in seen_targets],
        "official_target_slide_count": target_slide_count,
        "source_coverage_complete": True,
        "target_indices_unique": True,
        "target_coverage_rule": "Target indices must be in range and unique; unmapped target pages are allowed and remain governed by explicit revision operations.",
    }
    return mapped, excluded, coverage


def build_adaptation(source_path, source_hash, target_path, target_hash, page_map,
                     excluded_source_slides, target_slide_count):
    """Resolve canonical adaptation JSON from real current deck bytes/pages."""
    source_path, target_path = Path(source_path).resolve(), Path(target_path).resolve()
    if path_key(source_path) == path_key(target_path):
        raise RevisionError("adaptation source_starting_deck and target_template must be different actual files; omit adaptation for an ordinary same-deck edit.")
    actual_source_hash, actual_target_hash = sha(source_path), sha(target_path)
    if source_hash is not None and actual_source_hash != str(source_hash).lower():
        raise RevisionError("Actual source_starting_deck SHA-256 differs from its declared/inventory hash: " + str(source_path))
    if target_hash is not None and actual_target_hash != str(target_hash).lower():
        raise RevisionError("Actual target_template SHA-256 differs from its declared/inventory hash: " + str(target_path))
    # Opening both packages here makes revise/audit independent of prepare's
    # earlier inventory success and catches a non-deck exact-path substitution.
    records = source_slide_records(source_path)
    open_presentation(target_path)
    mapped, excluded, coverage = canonical_page_ledger(page_map, excluded_source_slides, records, target_slide_count)
    return {
        "schema": SCHEMA,
        "source_starting_deck": {"path": str(source_path), "sha256": actual_source_hash},
        "target_template": {"path": str(target_path), "sha256": actual_target_hash},
        "page_map": mapped,
        "excluded_source_slides": excluded,
        "coverage": coverage,
        "source_text_hash_algorithm": SOURCE_TEXT_HASH_ALGORITHM,
        "identity_scope": IDENTITY_SCOPE,
    }


def _declared_deck(value, base, label):
    if isinstance(value, str):
        raise RevisionError(label + " in a formal revision spec must be an object with exact path and sha256; roles are resolved only by prepare_spec.")
    if not isinstance(value, dict) or set(value) != {"path", "sha256"}:
        raise RevisionError(label + " in a formal revision spec must contain exactly path and sha256.")
    if not isinstance(value["path"], str) or not value["path"].strip():
        raise RevisionError(label + ".path must be a nonempty exact path.")
    if not isinstance(value["sha256"], str) or not SHA256_RE.fullmatch(value["sha256"]):
        raise RevisionError(label + ".sha256 must be a 64-character SHA-256 hexadecimal value.")
    path = resolve(base, value["path"])
    return path, value["sha256"].lower()


def validate_formal_adaptation(value, spec_parent, target_slide_count):
    """Independently validate a resolved spec/revision adaptation value.

    Raw four-field values with resolved path/hash objects are accepted for direct
    revise use.  If canonical fields are present, every derived field must equal
    a fresh recomputation rather than being repaired silently.
    """
    if not isinstance(value, dict):
        raise RevisionError("adaptation must be an object when present; null cannot remove or disable inheritance.")
    unknown = set(value) - CANONICAL_FIELDS
    if unknown:
        raise RevisionError("adaptation has unsupported fields: " + ", ".join(sorted(unknown)))
    if not RAW_FIELDS <= set(value):
        raise RevisionError("adaptation requires source_starting_deck, target_template, page_map and excluded_source_slides.")
    canonical_input = any(key in value for key in CANONICAL_FIELDS - RAW_FIELDS)
    if canonical_input and (set(value) != CANONICAL_FIELDS or value.get("schema") != SCHEMA):
        raise RevisionError("Canonical adaptation must contain exactly the deck-adaptation/1 resolved fields; derived coverage cannot be partially asserted.")
    source_path, source_hash = _declared_deck(value["source_starting_deck"], spec_parent, "source_starting_deck")
    target_path, target_hash = _declared_deck(value["target_template"], spec_parent, "target_template")
    measured = build_adaptation(source_path, source_hash, target_path, target_hash,
                                value["page_map"], value["excluded_source_slides"], target_slide_count)
    if canonical_input and measured != value:
        raise RevisionError("Frozen adaptation differs from independent real-deck recomputation (path/hash/page ledger/coverage/source text identity).")
    return measured


def require_initial_base_is_target(adaptation, base_path, base_hash):
    target = adaptation["target_template"]
    if path_key(base_path) != path_key(target["path"]) or str(base_hash).lower() != target["sha256"]:
        raise RevisionError("With adaptation on the first revision, base_deck must equal the resolved target_template actual path and SHA-256; the old starting_deck cannot remain the base/master source.")
