#!/usr/bin/env python3
"""Resolve an Agent-authored plan into a hash-bound formal revision spec.

A plan is not revision state.  It must explicitly provide source_pdf, base_deck,
and the four official constraints.  This tool resolves exact inventoried paths
(or unambiguous case-bound roles), validates history, and copies only real
current-base shape/slide preconditions.  It never authors scientific content.
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import math
import os
import sys
import tempfile
from pathlib import Path

from adaptation_core import (
    RAW_FIELDS as ADAPTATION_RAW_FIELDS,
    build_adaptation, require_initial_base_is_target,
)
from revision_core import (
    RevisionError, fixed_template_shape, geometry_rect_emu, load, norm, object_hash,
    open_presentation, resolve_shape, resolve_slide, shape_record, slide_precondition_hash,
)
from revise_deck import validate_history


OFFICIAL_FIELDS = ("audience", "language", "time_minutes", "target_slide_count")
SHAPE_OPS = {"replace_text", "replace_bullets", "bind_evidence"}
GEOMETRY_OPS = {"set_shape_geometry"}
TARGET_OPS = SHAPE_OPS | GEOMETRY_OPS
SLIDE_OPS = {"set_notes", "insert_figure", "insert_picture", "delete_slide"}
STRUCTURAL_OPS = {"add_slide", "delete_slide", "move_slide"}
KNOWN_OPS = TARGET_OPS | SLIDE_OPS | STRUCTURAL_OPS | {"move_slide"}
RESERVED_PLAN_FIELDS = {"id", "parent", "base_deck_sha256", "source_pdf_sha256"}


class PrepareError(ValueError):
    """A safe plan, inventory, history, or precondition rejection."""


def file_sha256(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def path_key(path):
    return os.path.normcase(str(Path(path).resolve()))


def json_bytes(value):
    return (json.dumps(value, ensure_ascii=False, indent=2) + "\n").encode("utf-8")


def walk_strings(value):
    if isinstance(value, dict):
        for child in value.values():
            yield from walk_strings(child)
    elif isinstance(value, list):
        for child in value:
            yield from walk_strings(child)
    elif isinstance(value, str):
        yield value


def load_inventory(inventory):
    names = ("materials.json", "source-pages.json", "deck-inventory.json")
    documents = {}
    for name in names:
        path = inventory / name
        if not path.is_file():
            raise PrepareError("Missing inspection input: " + str(path))
        documents[name] = load(path)
    records = {}

    def add(raw, kind, origin):
        if not isinstance(raw, dict) or not raw.get("path") or not raw.get("sha256"):
            raise PrepareError(origin + " has a record without exact path/sha256.")
        path = Path(raw["path"])
        if not path.is_absolute():
            raise PrepareError("Inspection record path is not an exact absolute path: %r" % raw["path"])
        path = path.resolve()
        expected = str(raw["sha256"]).lower()
        if len(expected) != 64 or any(c not in "0123456789abcdef" for c in expected):
            raise PrepareError("Invalid inspection SHA-256 for " + str(path))
        key = path_key(path)
        record = records.setdefault(key, {"path": path, "sha256": expected, "kinds": set(), "origins": set()})
        if record["sha256"] != expected:
            raise PrepareError("Inspection hashes disagree for " + str(path))
        record["kinds"].add(kind)
        record["origins"].add(origin)

    discovered = documents["materials.json"].get("actual_discovered_files")
    if not isinstance(discovered, list):
        raise PrepareError("materials.json actual_discovered_files is missing or invalid.")
    for raw in discovered:
        suffix = str(raw.get("suffix", "")).lower()
        if suffix == ".pdf":
            add(raw, "pdf", "materials.actual_discovered_files")
        elif suffix in {".pptx", ".pptm", ".potx", ".potm", ".ppt", ".pot"}:
            add(raw, "deck", "materials.actual_discovered_files")
    pdfs = documents["source-pages.json"].get("pdfs")
    decks = documents["deck-inventory.json"].get("presentations")
    if not isinstance(pdfs, list) or not isinstance(decks, list):
        raise PrepareError("source-pages/deck-inventory file arrays are missing or invalid.")
    for raw in pdfs:
        add(raw, "pdf", "source-pages.pdfs")
    for raw in decks:
        add(raw, "deck", "deck-inventory.presentations")

    case_record = documents["materials.json"].get("case")
    if not isinstance(case_record, dict) or not case_record.get("path") or not case_record.get("sha256"):
        raise PrepareError("materials.json does not bind the actual case path/hash.")
    case_path = Path(case_record["path"]).resolve()
    if not case_path.is_file() or file_sha256(case_path) != case_record["sha256"]:
        raise PrepareError("The actual case is missing or changed since inspection; refusing to infer case_id/roles.")
    case = load(case_path)
    case_id = case.get("case_id", case.get("id"))
    if not isinstance(case_id, str) or not case_id.strip():
        raise PrepareError("The actual case has no nonempty case_id/id.")
    return documents, records, case_path, case, case_id


def exact_path_candidates(value, bases):
    if not isinstance(value, str) or not value.strip():
        raise PrepareError("An exact input path must be a nonempty string or a role object.")
    raw = Path(value.strip().strip("\"'")).expanduser()
    candidates = [raw] if raw.is_absolute() else [base / raw for base in bases]
    existing = {}
    for candidate in candidates:
        try:
            resolved = candidate.resolve()
            if resolved.is_file():
                existing[path_key(resolved)] = resolved
        except OSError:
            pass
    if len(existing) > 1:
        raise PrepareError("Relative exact path resolves to multiple actual files; use an absolute path: " + value)
    if not existing:
        # Return the deterministic first interpretation so the caller can issue
        # a useful not-inventoried/missing error without trying basename matching.
        return candidates[0].resolve()
    return next(iter(existing.values()))


def public_record(record):
    return {"path": str(record["path"]), "sha256": record["sha256"],
            "kinds": sorted(record.get("kinds", [])), "inventory_origins": sorted(record.get("origins", []))}


def verify_selected(record, expected_kind, actual_hash=None):
    path = record["path"]
    if expected_kind not in record.get("kinds", {expected_kind}):
        raise PrepareError("Selected input is not an inventoried %s: %s" % (expected_kind, path))
    if not path.is_file():
        raise PrepareError("Selected actual input does not exist: " + str(path))
    digest = file_sha256(path)
    expected = actual_hash or record["sha256"]
    if digest != expected:
        raise PrepareError("Selected actual input SHA-256 differs from its real inventory/history precondition: " + str(path))
    return {"path": path, "sha256": digest, "kinds": set(record.get("kinds", {expected_kind})),
            "origins": set(record.get("origins", []))}


def resolve_selection(value, role_names, expected_kind, plan_path, inventory, case_path, documents, records,
                      extra_exact=None):
    """Resolve exactly one actual path; role candidates come from case bindings."""
    bases = [plan_path.parent.resolve(), inventory.resolve(), case_path.parent.resolve(), Path.cwd().resolve()]
    input_root = documents["materials.json"].get("input_root")
    if input_root:
        bases.insert(1, Path(input_root).resolve())
    if isinstance(value, dict):
        if set(value) != {"role"} or value.get("role") not in role_names:
            raise PrepareError("Path object must be exactly {'role': one of %s}." % (", ".join(sorted(role_names)),))
        role = value["role"]
        bound = case_value_candidates(role, case_path, documents, records, expected_kind, extra_exact=extra_exact)
        resolution = {"mode": "role", "requested": copy.deepcopy(value), "role": role,
                      "selection_rule": "Unique real case-bound inventory candidate only; filename hints are never used."}
        if bound is None:
            candidates = [record for record in records.values() if expected_kind in record["kinds"]]
        else:
            candidates = bound
        unique = {path_key(record["path"]): record for record in candidates}
        candidates = sorted(unique.values(), key=lambda record: str(record["path"]).casefold())
        resolution["candidates"] = [public_record(record) for record in candidates]
        if len(candidates) != 1:
            raise PrepareError("Role %r resolved to %d actual candidates, expected exactly one; use an exact actual path."
                               % (role, len(candidates)))
        selected = verify_selected(candidates[0], expected_kind)
        resolution["selected"] = public_record(selected)
        return selected, resolution
    if isinstance(value, str) and value.startswith("role:"):
        return resolve_selection({"role": value[5:]}, role_names, expected_kind, plan_path, inventory,
                                 case_path, documents, records, extra_exact=extra_exact)
    path = exact_path_candidates(value, bases)
    key = path_key(path)
    record = records.get(key)
    if record is None and extra_exact and key in extra_exact:
        record = extra_exact[key]
    if record is None:
        raise PrepareError("Exact path is not in the actual inspection (or permitted history tip): " + str(path))
    selected = verify_selected(record, expected_kind)
    resolution = {"mode": "exact_path", "requested": value,
                  "candidates": [public_record(record)], "selected": public_record(selected),
                  "selection_rule": "Exact resolved actual path; no basename or filename-hint matching."}
    return selected, resolution


def case_value_candidates(role, case_path, documents, records, expected_kind, extra_exact=None):
    """Return case-declared candidates, or None when the case has no such field."""
    # The caller attaches the already verified case object to this private key in
    # documents to keep role resolution independent of names and role_hint.
    case = documents["_verified_case"]
    if role not in case:
        return None
    texts = list(walk_strings(case[role]))
    if not texts:
        raise PrepareError("Case field %r has no usable exact path binding." % role)
    bases = [case_path.parent.resolve()]
    if documents["materials.json"].get("input_root"):
        bases.append(Path(documents["materials.json"]["input_root"]).resolve())
    found = {}
    for text in texts:
        path = exact_path_candidates(text, bases)
        key = path_key(path)
        record = records.get(key) or (extra_exact or {}).get(key)
        if record is None or expected_kind not in record.get("kinds", set()):
            raise PrepareError("Case field %r points outside the actual %s inventory: %s" % (role, expected_kind, text))
        found[key] = record
    return list(found.values())


def validate_official(value):
    if not isinstance(value, dict):
        raise PrepareError("Plan official must explicitly contain audience, language, time_minutes and target_slide_count.")
    for field in OFFICIAL_FIELDS:
        if field not in value:
            raise PrepareError("Missing official.%s; prepare_spec never guesses official constraints." % field)
    for field in ("audience", "language"):
        if not isinstance(value[field], str) or not value[field].strip():
            raise PrepareError("official.%s must be copied as a nonempty official string." % field)
    minutes = value["time_minutes"]
    if isinstance(minutes, bool) or not isinstance(minutes, (int, float)) or not math.isfinite(float(minutes)) or minutes <= 0:
        raise PrepareError("official.time_minutes must be a positive finite number copied from the task/case.")
    count = value["target_slide_count"]
    if isinstance(count, bool) or not isinstance(count, int) or count < 1:
        raise PrepareError("official.target_slide_count must be a positive integer copied from the task/case.")
    return copy.deepcopy(value)


def prepare_adaptation(raw, supplied, current_revision, has_history, base, official,
                       plan_path, inventory, case_path, documents, records):
    """Resolve/inherit adaptation through the same real inventory selector as other inputs."""
    previous = (current_revision or {}).get("adaptation")
    if not supplied:
        if previous is None:
            return None, None
        # Re-resolve the inherited exact identities and recompute every source
        # text hash.  Inheritance never means copying an unverified self-report.
        raw = {
            "source_starting_deck": previous["source_starting_deck"]["path"],
            "target_template": previous["target_template"]["path"],
            "page_map": copy.deepcopy(previous["page_map"]),
            "excluded_source_slides": copy.deepcopy(previous["excluded_source_slides"]),
        }
        inheritance_mode = "inherited_from_current_validated_revision"
    else:
        inheritance_mode = "reprovided_and_checked_against_current_revision" if has_history else "declared_on_first_revision"
        if has_history and previous is None:
            raise PrepareError("adaptation cannot be introduced after a lineage's first revision; start a new target-template lineage.")
    if not isinstance(raw, dict) or set(raw) != ADAPTATION_RAW_FIELDS:
        raise PrepareError("Plan adaptation must contain exactly source_starting_deck, target_template, page_map and excluded_source_slides.")
    source, source_resolution = resolve_selection(
        raw["source_starting_deck"], {"starting_deck"}, "deck", plan_path, inventory,
        case_path, documents, records)
    target, target_resolution = resolve_selection(
        raw["target_template"], {"template"}, "deck", plan_path, inventory,
        case_path, documents, records)
    adaptation = build_adaptation(
        source["path"], source["sha256"], target["path"], target["sha256"],
        raw["page_map"], raw["excluded_source_slides"], official["target_slide_count"])
    if previous is not None:
        if adaptation != previous:
            raise PrepareError("Reprovided adaptation is not identical to the current validated revision after real path/hash/page-ledger recomputation; adaptation is immutable within a lineage.")
        adaptation = copy.deepcopy(previous)
    else:
        require_initial_base_is_target(adaptation, base["path"], base["sha256"])
    mapping = {
        "schema": "academic-ppt-adaptation-resolution/1",
        "inheritance": {"mode": inheritance_mode, "supplied_in_plan": supplied,
                        "current_validated_revision_had_adaptation": previous is not None,
                        "immutable_within_lineage": True},
        "source_starting_deck": {**source_resolution, "actual_sha256": source["sha256"]},
        "target_template": {**target_resolution, "actual_sha256": target["sha256"]},
        "base_target_identity": {
            "required_on_first_revision": not has_history,
            "base_deck": {"path": str(base["path"]), "sha256": base["sha256"]},
            "matches_target_on_first_revision": (path_key(base["path"]) == path_key(target["path"]) and
                                                  base["sha256"] == target["sha256"]) if not has_history else None,
            "later_revision_rule": "base_deck remains the validated current presentation; the immutable v001 base remains the target template",
        },
        "page_map": copy.deepcopy(adaptation["page_map"]),
        "excluded_source_slides": copy.deepcopy(adaptation["excluded_source_slides"]),
        "coverage": copy.deepcopy(adaptation["coverage"]),
        "source_text_hash_algorithm": adaptation["source_text_hash_algorithm"],
        "identity_scope": adaptation["identity_scope"],
    }
    return adaptation, mapping


def validated_history(output_dir, case_id):
    try:
        history, entries = validate_history(output_dir)
    except (RevisionError, json.JSONDecodeError, OSError) as exc:
        raise PrepareError("History validation failed: %s" % exc)
    if (output_dir / "history.json").is_file() and not entries:
        raise PrepareError("An existing empty history is not a valid new-revision state.")
    if not entries:
        if output_dir.exists() and any(output_dir.iterdir()):
            # Other unrelated files are harmless, but a presentation without
            # history was already rejected by validate_history.  Keep this branch
            # explicit and do not treat output-dir as revision state evidence.
            pass
        return history, entries, None, None
    if history.get("schema") != "academic-ppt-history/1":
        raise PrepareError("Unsupported or missing history schema.")
    tip = entries[-1]
    current = output_dir / "presentation.pptx"
    current_revision_path = output_dir / "revision.json"
    immutable_revision_path = output_dir / tip["revision"]
    if not current_revision_path.is_file() or file_sha256(current_revision_path) != tip["revision_sha256"]:
        raise PrepareError("Current revision.json is missing or does not equal the validated history tip.")
    revision = load(immutable_revision_path)
    if revision.get("id") != tip["id"] or revision.get("parent") != tip["parent"]:
        raise PrepareError("History tip revision identity is inconsistent.")
    if str(revision.get("case_id", tip.get("case_id", ""))) != case_id:
        raise PrepareError("History case_id differs from the actual case; refuse to join lineages.")
    return history, entries, current, revision


def check_supplied(mapping, key, actual):
    if key in mapping and mapping[key] != actual:
        raise PrepareError("Supplied %s does not equal the actual current-base original; refusing to overwrite or guess it." % key)


def prepare_operations(operations, base_path):
    if not isinstance(operations, list):
        raise PrepareError("Plan operations must be an explicit ordered array; no scientific/content default is supplied.")
    structural = [op.get("op") for op in operations if isinstance(op, dict) and op.get("op") in STRUCTURAL_OPS]
    add_only_batch = bool(operations) and all(isinstance(op, dict) and op.get("op") == "add_slide" for op in operations)
    if structural and len(operations) != 1 and not add_only_batch:
        raise PrepareError("delete_slide/move_slide must be a separate single-operation revision; add_slide may be batched only when every operation is add_slide. "
                           "Structural index shifts can invalidate later base hashes; prepare_spec does not pretend to simulate them.")
    prs = open_presentation(base_path)
    mappings, visible_changed, changed_shapes = [], set(), set()
    for index, original in enumerate(operations):
        if not isinstance(original, dict) or original.get("op") not in KNOWN_OPS:
            raise PrepareError("Operation %d has an unsupported/missing op; no implicit global edit exists." % (index + 1))
        operation = copy.deepcopy(original)
        kind = operation["op"]
        mapping = {"operation_index": index, "op": kind, "precondition_basis": "actual resolved current base, before this revision",
                   "injected": {}, "actual": {}}
        reference = "from_index" if kind == "move_slide" else "slide_index"
        if kind != "add_slide":
            if reference not in operation:
                raise PrepareError("%s operation %d requires explicit %s." % (kind, index + 1, reference))
            slide = resolve_slide(prs, operation[reference])
            slide_id = int(slide.slide_id)
            actual_slide_hash = slide_precondition_hash(slide)
            mapping["actual"].update({"slide_index": operation[reference], "slide_id": slide_id,
                                      "expected_slide_hash": actual_slide_hash})
            if kind in SLIDE_OPS or kind == "move_slide":
                if kind in {"set_notes", "insert_figure", "insert_picture"} and slide_id in visible_changed:
                    raise PrepareError("Operation %d (%s) needs a slide hash after an earlier visible edit on the same page. "
                                       "Split revisions or order same-page set_notes before figure/picture insertion; no forward hash was simulated."
                                       % (index + 1, kind))
                check_supplied(operation, "expected_slide_hash", actual_slide_hash)
                if "expected_slide_hash" not in operation:
                    operation["expected_slide_hash"] = actual_slide_hash
                    mapping["injected"]["expected_slide_hash"] = actual_slide_hash
            if kind in TARGET_OPS:
                target = operation.get("target")
                shape = resolve_shape(slide, target)
                shape_id = int(shape.shape_id)
                if (slide_id, shape_id) in changed_shapes:
                    raise PrepareError("Operation %d targets a shape whose base precondition was consumed by an earlier visible edit. "
                                       "Split revisions or edit distinct targets; prepare_spec does not invent a post-edit hash." % (index + 1))
                if kind in GEOMETRY_OPS:
                    if fixed_template_shape(shape):
                        raise PrepareError("set_shape_geometry cannot target FOOTER, slide number, header, date or another fixed template placeholder.")
                    if not norm(operation.get("reason")):
                        raise PrepareError("set_shape_geometry requires an explicit nonempty operation reason.")
                    realized_rect = geometry_rect_emu(operation.get("rect_in"), prs)
                    mapping["actual"]["requested_rect_in"] = copy.deepcopy(operation["rect_in"])
                    mapping["actual"]["realized_rect_emu"] = realized_rect
                actual = shape_record(shape)
                if kind in SHAPE_OPS and "text" not in actual:
                    raise PrepareError("Shape operation %d resolved to a non-text shape." % (index + 1))
                # All three values are genuine and redundant.  revise_deck uses
                # the shape hash first and can equally consume text+bbox alone.
                supplied_target = copy.deepcopy(target)
                for container in (supplied_target, operation):
                    check_supplied(container, "expected_shape_hash", actual["expected_shape_hash"])
                    check_supplied(container, "expected_text", actual.get("text", ""))
                    if "expected_bbox_emu" in container and container["expected_bbox_emu"] != actual["bbox_emu"]:
                        raise PrepareError("Supplied expected_bbox_emu does not equal the actual current-base shape geometry.")
                target = operation["target"]
                for key, actual_key in (("expected_shape_hash", "expected_shape_hash"), ("expected_text", "text"),
                                        ("expected_bbox_emu", "bbox_emu")):
                    value = actual[actual_key] if actual_key != "text" else actual.get("text", "")
                    if key not in target:
                        target[key] = copy.deepcopy(value)
                        mapping["injected"]["target." + key] = copy.deepcopy(value)
                    # Top-level expected_* remains supported by revise_deck.  If
                    # supplied, it was validated above; otherwise target is canonical.
                mapping["actual"].update({"shape_id": shape_id, "name": actual["name"],
                                          "expected_shape_hash": actual["expected_shape_hash"],
                                          "expected_text": actual.get("text", ""), "expected_bbox_emu": actual["bbox_emu"]})
                if kind in {"replace_text", "replace_bullets", "set_shape_geometry"}:
                    changed_shapes.add((slide_id, shape_id))
                    visible_changed.add(slide_id)
            if kind in {"insert_figure", "insert_picture"}:
                visible_changed.add(slide_id)
        operations[index] = operation
        mappings.append(mapping)
    return operations, mappings


def prepare(plan_path, inventory, output_dir, out):
    plan_path, inventory, output_dir, out = (path.resolve() for path in (plan_path, inventory, output_dir, out))
    if not plan_path.is_file() or not inventory.is_dir():
        raise PrepareError("Actual --plan JSON and --inventory inspection directory are required.")
    plan = load(plan_path)
    if not isinstance(plan, dict):
        raise PrepareError("Plan root must be an object.")
    reserved = sorted(RESERVED_PLAN_FIELDS & set(plan))
    if reserved:
        raise PrepareError("Plan is not revision state; remove reserved fields: " + ", ".join(reserved))
    for required in ("source_pdf", "base_deck", "official", "operations", "reason"):
        if required not in plan:
            raise PrepareError("Missing required plan field %s; no default was inferred." % required)
    if not norm(plan.get("reason")):
        raise PrepareError("Plan reason must be nonempty and Agent-authored.")
    official = validate_official(plan["official"])
    documents, records, case_path, case, case_id = load_inventory(inventory)
    documents["_verified_case"] = case
    if "case_id" in plan and plan["case_id"] != case_id:
        raise PrepareError("Plan case_id does not equal the actual case; case_id is copied, never selected by prepare_spec.")

    history, entries, current, current_revision = validated_history(output_dir, case_id)
    extra_exact = {}
    if entries:
        tip = entries[-1]
        extra_exact[path_key(current)] = {"path": current, "sha256": tip["snapshot_sha256"],
                                          "kinds": {"deck"}, "origins": {"validated_history.current_presentation"}}
    source, source_resolution = resolve_selection(plan["source_pdf"], {"source_pdf"}, "pdf", plan_path, inventory,
                                                  case_path, documents, records)
    base, base_resolution = resolve_selection(plan["base_deck"], {"template", "starting_deck"}, "deck", plan_path, inventory,
                                              case_path, documents, records, extra_exact=extra_exact)
    if entries:
        if path_key(base["path"]) != path_key(current) or base["sha256"] != entries[-1]["snapshot_sha256"]:
            raise PrepareError("With existing history, base_deck must be the exact current presentation.pptx; arbitrary template/old base selection is forbidden.")
        previous_source = current_revision.get("source", {})
        if path_key(source["path"]) != path_key(previous_source.get("source_pdf", "")) or source["sha256"] != previous_source.get("source_pdf_sha256"):
            raise PrepareError("With existing history, source_pdf must remain the exact same actual source and hash.")
        previous_official = current_revision.get("official", {})
        for field in OFFICIAL_FIELDS:
            if official[field] != previous_official.get(field):
                raise PrepareError("Official constraint %s cannot change in a later plan." % field)
        # Preserve any additional frozen official fields while requiring overlap equality.
        for key, value in previous_official.items():
            if key in official and official[key] != value:
                raise PrepareError("Official constraint %s cannot change in a later plan." % key)
            official.setdefault(key, copy.deepcopy(value))
        revision_id, parent = "v%03d" % (len(entries) + 1), entries[-1]["id"]
    else:
        revision_id, parent = "v001", None
    adaptation, adaptation_resolution = prepare_adaptation(
        plan.get("adaptation"), "adaptation" in plan, current_revision, bool(entries), base, official,
        plan_path, inventory, case_path, documents, records)
    spec = copy.deepcopy(plan)
    spec.update({"id": revision_id, "parent": parent, "case_id": case_id,
                 "base_deck": str(base["path"]), "base_deck_sha256": base["sha256"],
                 "source_pdf": str(source["path"]), "source_pdf_sha256": source["sha256"],
                 "official": official})
    if adaptation is not None:
        spec["adaptation"] = adaptation
    operations, operation_mappings = prepare_operations(spec["operations"], base["path"])
    spec["operations"] = operations
    if spec.get("restore_version"):
        if not entries or operations:
            raise PrepareError("restore_version requires existing history and an empty operations array.")

    sidecar = out.with_suffix(".mapping.json")
    if out.exists() or sidecar.exists():
        raise PrepareError("Formal spec or mapping sidecar already exists; refusing to overwrite preparation evidence.")
    if path_key(out) in {path_key(plan_path), path_key(case_path)}:
        raise PrepareError("Output spec must not overwrite the plan or actual case.")
    if file_sha256(base["path"]) != base["sha256"] or file_sha256(source["path"]) != source["sha256"]:
        raise PrepareError("Source/base changed while preparing; no spec was committed.")
    if adaptation is not None:
        for role in ("source_starting_deck", "target_template"):
            selected = adaptation[role]
            if file_sha256(selected["path"]) != selected["sha256"]:
                raise PrepareError("Adaptation %s changed while preparing; no spec was committed." % role)
    mapping = {
        "schema": "academic-ppt-plan-resolution/1",
        "status": "prepared",
        "plan": {"path": str(plan_path), "sha256": file_sha256(plan_path)},
        "inventory_dir": str(inventory),
        "inventory_sha256": {name: file_sha256(inventory / name) for name in
                             ("materials.json", "source-pages.json", "deck-inventory.json")},
        "case": {"path": str(case_path), "sha256": file_sha256(case_path), "case_id": case_id},
        "revision_assignment": {"id": revision_id, "parent": parent,
                                "history_tip": entries[-1]["id"] if entries else None,
                                "history_head_chain_hash": entries[-1]["chain_hash"] if entries else None},
        "source_pdf": {**source_resolution, "actual_sha256": source["sha256"]},
        "base_deck": {**base_resolution, "actual_sha256": base["sha256"],
                      "required_current_history_base": bool(entries)},
        **({"adaptation": adaptation_resolution} if adaptation_resolution is not None else {}),
        "official": official,
        "official_provenance": {"mode": "Agent supplied explicit plan values; prepare_spec checked presence and history equality only",
                                "task": documents["materials.json"].get("task", {})},
        "operations": operation_mappings,
        "scientific_content_generated": False,
        "scientific_defaults_added": False,
        "precondition_warning": "All inserted preconditions are actual current-base values. Delete/move are single-operation revisions; an add_slide batch is accepted only when every operation is add_slide and revise independently enforces the official final slide count. No post-edit hash simulation is claimed.",
    }
    spec_payload = json_bytes(spec)
    mapping["spec_sha256"] = hashlib.sha256(spec_payload).hexdigest()
    mapping_payload = json_bytes(mapping)
    out.parent.mkdir(parents=True, exist_ok=True)
    spec_temp = mapping_temp = None
    try:
        fd, spec_temp = tempfile.mkstemp(prefix=out.name + ".", dir=str(out.parent))
        with os.fdopen(fd, "wb") as handle:
            handle.write(spec_payload)
        fd, mapping_temp = tempfile.mkstemp(prefix=sidecar.name + ".", dir=str(sidecar.parent))
        with os.fdopen(fd, "wb") as handle:
            handle.write(mapping_payload)
        os.replace(spec_temp, out)
        spec_temp = None
        os.replace(mapping_temp, sidecar)
        mapping_temp = None
    finally:
        for temp in (spec_temp, mapping_temp):
            if temp and os.path.exists(temp):
                os.unlink(temp)
    return spec, mapping, sidecar


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--plan", required=True, type=Path, help="Agent-authored plan JSON (not a formal revision state).")
    parser.add_argument("--inventory", required=True, type=Path, help="inspection directory from inspect_materials.py.")
    parser.add_argument("--output-dir", required=True, type=Path, help="Revision output directory; existing history, if any, controls id/parent/base.")
    parser.add_argument("--out", required=True, type=Path, help="New formal revision SPEC.json consumed by revise_deck.py.")
    args = parser.parse_args()
    try:
        spec, mapping, sidecar = prepare(args.plan, args.inventory, args.output_dir, args.out)
        print(json.dumps({"status": "prepared", "id": spec["id"], "parent": spec["parent"],
                          "base_deck_sha256": spec["base_deck_sha256"], "source_pdf_sha256": spec["source_pdf_sha256"],
                          "spec": str(args.out.resolve()), "mapping": str(sidecar)}, ensure_ascii=False))
        return 0
    except (PrepareError, RevisionError, json.JSONDecodeError, OSError) as exc:
        print("PREPARE REJECTED: " + str(exc), file=sys.stderr)
        return 2
    except Exception as exc:
        print("PREPARE FAILED: " + str(exc), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
