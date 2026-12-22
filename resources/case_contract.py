#!/usr/bin/env python3
"""Case-contract parsing, official-constraint discovery and result mirroring helpers.

All values are read from the real case/task; heuristic fallbacks are recorded as
uncertainty instead of being presented as organizer-frozen facts.
"""
from __future__ import annotations

import copy
import hashlib
import json
import re
from pathlib import Path
from typing import Any


def load_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def write_json(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def _contract_root(case):
    for key in ("output_contract", "outputContract", "contract", "contracts"):
        value = case.get(key) if isinstance(case, dict) else None
        if value:
            return value
    return None


def contract_spec(case):
    """Return (field order, required names, per-field schema/description, raw contract)."""
    root = _contract_root(case)
    fields, required, schemas = [], [], {}
    if isinstance(root, list):
        for item in root:
            if isinstance(item, str):
                name = item.strip()
                if name and name not in fields:
                    fields.append(name)
            elif isinstance(item, dict):
                name = item.get("name") or item.get("key") or item.get("field")
                if isinstance(name, str) and name.strip():
                    name = name.strip()
                    if name not in fields:
                        fields.append(name)
                    schema = item.get("schema", item.get("type", item.get("description", "")))
                    schemas[name] = schema
                    if item.get("required") is True:
                        required.append(name)
    elif isinstance(root, dict):
        for key in ("fields", "properties", "outputs"):
            if key in root:
                nested = root[key]
                if isinstance(nested, dict):
                    for name, schema in nested.items():
                        name = str(name)
                        if name not in fields:
                            fields.append(name)
                        schemas[name] = schema
                        if isinstance(schema, dict) and (schema.get("required") is True or
                                                        root.get("required") is not None and name in (root.get("required") or [])):
                            required.append(name)
                elif isinstance(nested, list):
                    for item in nested:
                        if isinstance(item, str) and item not in fields:
                            fields.append(item)
                        elif isinstance(item, dict) and isinstance(item.get("name"), str):
                            name = item["name"]
                            if name not in fields:
                                fields.append(name)
                            schemas[name] = item.get("schema", item.get("type", ""))
                            if item.get("required") is True:
                                required.append(name)
                root_required = root.get("required", root.get("required_fields", []))
                if isinstance(root_required, list):
                    for name in root_required:
                        if isinstance(name, str) and name not in required:
                            required.append(name)
                break
        if not fields:
            metadata = {"title", "description", "type", "version", "$schema", "additionalProperties",
                        "required", "required_fields", "fields", "properties", "outputs"}
            for key, schema in root.items():
                if key not in metadata:
                    fields.append(str(key))
                    schemas[str(key)] = schema
            for name in root.get("required", root.get("required_fields", [])) or []:
                if isinstance(name, str) and name not in required:
                    required.append(name)
    return fields, required, schemas, root


def expected_type(schema):
    if isinstance(schema, str):
        lowered = schema.casefold()
        for kind, words in (("string", ("string", "path", "file", "文本", "路径", "文件")),
                            ("array", ("array", "list", "列表")),
                            ("boolean", ("bool", "boolean", "是否")),
                            ("integer", ("integer", "int", "整数")),
                            ("number", ("number", "float", "数值")),
                            ("object", ("object", "dict", "对象"))):
            if any(word in lowered for word in words):
                return kind
        return None
    if isinstance(schema, dict):
        kind = schema.get("type")
        if isinstance(kind, list):
            kind = next((item for item in kind if item != "null"), kind[0] if kind else None)
        if kind in {"string", "array", "boolean", "integer", "number", "object"}:
            return kind
        return expected_type(schema.get("description", ""))
    return None


def array_item_type(schema):
    if isinstance(schema, dict):
        items = schema.get("items")
        if isinstance(items, dict):
            return expected_type(items.get("type", items))
        if isinstance(items, str):
            return expected_type(items)
    return None


def empty_for_type(schema):
    kind = expected_type(schema)
    if kind == "array":
        return []
    if kind == "object":
        return {}
    if kind == "boolean":
        return None
    return None


def _walk_strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, dict):
        for child in value.values():
            yield from _walk_strings(child)
    elif isinstance(value, list):
        for child in value:
            yield from _walk_strings(child)


def _extract_int(value, minimum=1, maximum=100):
    if isinstance(value, bool):
        return None
    if isinstance(value, int) and minimum <= value <= maximum:
        return value
    if isinstance(value, float) and value.is_integer() and minimum <= int(value) <= maximum:
        return int(value)
    return None


def _extract_positive_number(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)) and value > 0:
        return float(value)
    if isinstance(value, str):
        match = re.search(r"\d+(?:\.\d+)?", value)
        if match:
            number = float(match.group(0))
            if number > 0:
                return number
    return None


def discover_official(case, task_text):
    """Parse explicit case fields first, then task text; record fallback uncertainty."""
    official = {}
    sources = {}
    uncertainties = []
    if not isinstance(case, dict):
        case = {}
    # Audience
    audience = None
    for key in ("audience", "target_audience", "audience_description"):
        value = case.get(key)
        if isinstance(value, str) and value.strip():
            audience = value.strip()
            sources["audience"] = "case.json:" + key
            break
    if audience is None:
        for pattern in (r"(?:听众|受众|对象|面向)[：:为是 ]*([^\n。；;]{2,80})",
                        r"(?:audience|for)\s*(?:is|:)\s*([^\n.;]{2,80})",
                        r"(?:^|[,;，；:：]\s*)([^\n,;，；]{2,60}?(?:reviewers?|audience|students?|researchers?|experts?|评审|听众|专家|学生|研究者))(?=[,.;，；。]|$)"):
            match = re.search(pattern, task_text, re.I | re.M)
            if match:
                audience = match.group(1).strip(" ，,。.;；")
                sources["audience"] = "task.md regex"
                break
    if audience is None:
        audience = "Academic seminar audience"
        sources["audience"] = "fallback_estimate"
        uncertainties.append({"category": "cannot_judge", "field": "official.audience",
                              "note": "No exact audience string found; fallback retained for partial build and requires Agent review."})
    official["audience"] = audience
    # Language
    language = None
    for key in ("language", "talk_language", "presentation_language", "locale"):
        value = case.get(key)
        if isinstance(value, str) and value.strip():
            language = value.strip()
            sources["language"] = "case.json:" + key
            break
    if language is None:
        patterns = ((r"(?:语言|language)[：:为是 ]*([^\n。；;]{2,30})", "task.md regex language field"),
                    (r"(?:中文|汉语|普通话)", "task.md Chinese cue"),
                    (r"\bEnglish\b", "task.md English cue"))
        for pattern, label in patterns:
            match = re.search(pattern, task_text, re.I)
            if match:
                language = match.group(1).strip() if match.lastindex else ("中文" if "Chinese" in label else "English")
                sources["language"] = label
                break
    if language is None:
        language = "中文" if re.search(r"[\u4e00-\u9fff]", task_text) else "English"
        sources["language"] = "fallback_from_task_script"
        uncertainties.append({"category": "cannot_judge", "field": "official.language",
                              "note": "Explicit language not stated; inferred from task script for partial build."})
    official["language"] = language
    # Time in minutes
    minutes = None
    for parent_label, parent in (("case", case), ("constraints", case.get("constraints") if isinstance(case.get("constraints"), dict) else {})):
        for key in ("duration_seconds", "time_seconds", "talk_seconds"):
            value = _extract_positive_number(parent.get(key))
            if value is not None:
                minutes = value / 60.0
                sources["time_minutes"] = "%s:%s" % (parent_label, key)
                break
        if minutes is not None:
            break
        for key in ("duration_minutes", "time_minutes", "minutes"):
            value = _extract_positive_number(parent.get(key))
            if value is not None:
                minutes = value
                sources["time_minutes"] = "%s:%s" % (parent_label, key)
                break
        if minutes is not None:
            break
    if minutes is None:
        patterns = (
            (r"(?:时长|汇报时间|演讲时间|时间|duration|time)\s*[：:为是]?\s*(\d+(?:\.\d+)?)\s*(?:分钟|min(?:ute)?s?)", 1.0),
            (r"(?:时长|汇报时间|报告时间|演讲时间|duration|time)\s*[：:为是]?\s*(\d+(?:\.\d+)?)\s*(?:秒|s(?:ec(?:ond)?s?)?)", 1.0 / 60.0),
            (r"(\d+(?:\.\d+)?)\s*(?:分钟|min(?:ute)?s?)\s*(?:的)?(?:学术|口头|报告|汇报|演讲)", 1.0),
            (r"(\d+(?:\.\d+)?)\s*[- ]?min(?:ute)?\s*(?:talk|presentation|report)", 1.0),
            (r"(\d+(?:\.\d+)?)\s*(?:minutes?|mins?)\b", 1.0),
            (r"(?<![\d.])(\d+(?:\.\d+)?)\s*分钟", 1.0),
        )
        for pattern, factor in patterns:
            match = re.search(pattern, task_text, re.I)
            if match:
                value = float(match.group(1)) * factor
                if value > 0:
                    minutes = value
                    sources["time_minutes"] = "task.md regex"
                    break
    if minutes is None:
        minutes = 15.0
        sources["time_minutes"] = "fallback_estimate"
        uncertainties.append({"category": "cannot_judge", "field": "official.time_minutes",
                              "note": "No parseable duration found; 15-minute fallback requires Agent review."})
    official["time_minutes"] = int(minutes) if abs(minutes - round(minutes)) < 1e-9 else round(minutes, 3)
    # Target slide count
    count = None
    for parent_label, parent in (("case", case), ("constraints", case.get("constraints") if isinstance(case.get("constraints"), dict) else {})):
        for key in ("slide_count", "slideCount", "n_slides", "num_slides", "page_count", "pages"):
            value = _extract_int(parent.get(key))
            if value is not None:
                count = value
                sources["target_slide_count"] = "%s:%s" % (parent_label, key)
                break
        if count is not None:
            break
    if count is None:
        patterns = (
            r"(?:正好|恰好|固定|总共|共|限制为|不超过|最多|at most|exactly|total of)?\s*(\d{1,2})\s*(?:页|张)\s*(?:slide|slides|页面|PPT)?",
            r"(?:exactly|fixed|total of|at most|maximum of|up to)\s*(\d{1,2})\s*(?:slides?|pages?)",
            r"(\d{1,2})\s*[- ]?slide\s*(?:deck|presentation|talk|report)",
        )
        for pattern in patterns:
            matches = [m for m in re.finditer(pattern, task_text, re.I)]
            if matches:
                value = int(matches[-1].group(1))
                if 1 <= value <= 100:
                    count = value
                    sources["target_slide_count"] = "task.md regex"
                    break
    if count is None:
        count = None
        sources["target_slide_count"] = "missing_from_case_and_task"
        uncertainties.append({"category": "cannot_judge", "field": "official.target_slide_count",
                              "note": "Target slide count was not explicit in case/task; inspect actual task and set before final build."})
    official["target_slide_count"] = count
    return official, sources, uncertainties


def discover_roles(case, inventory, task_text=""):
    """Resolve source PDF, target template and optional starting deck with recorded evidence."""
    materials = inventory.get("materials.json", {}) if isinstance(inventory, dict) else {}
    decks_doc = inventory.get("deck-inventory.json", {}) if isinstance(inventory, dict) else {}
    pdfs_doc = inventory.get("source-pages.json", {}) if isinstance(inventory, dict) else {}
    decks = decks_doc.get("presentations", []) if isinstance(decks_doc, dict) else []
    pdfs = pdfs_doc.get("pdfs", []) if isinstance(pdfs_doc, dict) else []
    records = {}
    for deck in decks:
        records[deck.get("path")] = deck
    case_text = "\n".join(_walk_strings(case)) if isinstance(case, dict) else ""
    role = {"source_pdf": None, "target_template": None, "starting_deck": None,
            "role_evidence": {}, "uncertainty": []}
    # Source PDF: prefer explicit case source_pdf/paper/source references.
    pdf_candidates = [item for item in pdfs if item.get("status") != "unreadable"]
    if not pdf_candidates:
        pdf_candidates = pdfs
    if pdf_candidates:
        chosen = None
        for key in ("source_pdf", "sourcePdf", "paper", "paper_path", "research_pdf", "source"):
            value = case.get(key) if isinstance(case, dict) else None
            for text in _walk_strings(value):
                clean = str(text).strip().strip("\"'")
                text_name = Path(clean).name if clean else ""
                for item in pdf_candidates:
                    path = Path(item.get("path", "")).resolve()
                    exact = False
                    try:
                        exact = Path(clean).expanduser().exists() and path == Path(clean).expanduser().resolve()
                    except OSError:
                        exact = False
                    if exact:
                        chosen = item
                        role["role_evidence"]["source_pdf"] = "case.json:" + key
                        break
                    if text_name and (path.name == text_name or path.name in clean):
                        chosen = item
                        role["role_evidence"]["source_pdf"] = "case.json:" + key + " (basename match)"
                        break
                if chosen:
                    break
            if chosen:
                break
        if chosen is None:
            chosen = sorted(pdf_candidates, key=lambda item: (-int(item.get("text_characters") or 0), str(item.get("path"))))[0]
            role["role_evidence"]["source_pdf"] = "largest extractable text corpus among inventoried PDFs"
        role["source_pdf"] = {"path": chosen.get("path"), "sha256": chosen.get("sha256")}
    # Deck role bindings by exact/basename references in case.
    template_decks, starting_decks = [], []
    template_keys = ("target_template", "template", "template_path", "template_file", "targetTemplate")
    starting_keys = ("starting_deck", "start_deck", "existing_deck", "old_deck", "draft_deck", "startingDeck")
    for key in template_keys:
        for text in _walk_strings(case.get(key) if isinstance(case, dict) else None):
            for deck in decks:
                path = Path(deck.get("path", ""))
                if path.name == Path(text).name or path.name in text or str(path) == str(Path(text)):
                    if deck not in template_decks:
                        template_decks.append(deck)
                        role["role_evidence"]["target_template"] = "case.json:" + key
    for key in starting_keys:
        for text in _walk_strings(case.get(key) if isinstance(case, dict) else None):
            for deck in decks:
                path = Path(deck.get("path", ""))
                if path.name == Path(text).name or path.name in text or str(path) == str(Path(text)):
                    if deck not in starting_decks:
                        starting_decks.append(deck)
                        role["role_evidence"]["starting_deck"] = "case.json:" + key
    # Remove overlap: same deck cannot be both unless task explicitly in-place.
    if template_decks and starting_decks and template_decks[0].get("path") == starting_decks[0].get("path"):
        # same file: interpret as in-place starting deck carrying template; no distinct target adaptation
        role["target_template"] = {"path": starting_decks[0].get("path"), "sha256": starting_decks[0].get("sha256")}
        role["starting_deck"] = None
        role["role_evidence"]["in_place_deck"] = "case binds the same deck as starting/template; use in-place adaptation"
        return role
    if not template_decks and not starting_decks:
        # Heuristic classification from actual contents; record as uncertain.
        empty = [deck for deck in decks if int(deck.get("slide_count") or 0) == 0]
        populated = [deck for deck in decks if int(deck.get("slide_count") or 0) > 0]
        if len(decks) == 2:
            if len(empty) == 1:
                template_decks = empty
                starting_decks = populated
                role["role_evidence"]["heuristic"] = "one zero-slide template and one populated starting deck"
            else:
                # More layouts typically denotes template package; otherwise first with template name hint.
                template_decks = sorted(decks, key=lambda item: (-len(item.get("layouts") or []), item.get("path")))[0:1]
                starting_decks = [item for item in decks if item not in template_decks]
                role["role_evidence"]["heuristic"] = "larger layout inventory treated as target template"
                role["uncertainty"].append({"category": "cannot_judge", "field": "role_resolution",
                                           "note": "Case did not explicitly bind template/starting deck; heuristic roles require review."})
        elif len(decks) == 1:
            deck = decks[0]
            hint = str(deck.get("role_hint") or "")
            asks_edit = any(word in task_text.casefold() for word in ("existing", "starting", "migrate", "adapt", "旧稿", "起始", "原稿", "已有", "迁移"))
            asks_template = any(word in task_text.casefold() for word in ("template", "master", "模板", "母版"))
            if int(deck.get("slide_count") or 0) > 0 and asks_edit:
                starting_decks = [deck]
                role["role_evidence"]["heuristic"] = "single populated deck with adaptation wording -> starting deck (in-place if it also carries the template)"
                # A single deck cannot be a distinct target template; use in-place.
                role["target_template"] = {"path": deck.get("path"), "sha256": deck.get("sha256")}
                role["starting_deck"] = None
            elif "template" in hint or asks_template or int(deck.get("slide_count") or 0) == 0:
                template_decks = [deck]
                role["role_evidence"]["heuristic"] = "single template-like deck"
            else:
                template_decks = [deck]
                role["role_evidence"]["heuristic"] = "single inventoried deck treated as target template for template-only generation"
        elif len(decks) > 2:
            template_decks = sorted(decks, key=lambda item: (-len(item.get("layouts") or []), item.get("path")))[0:1]
            starting_decks = sorted([item for item in decks if item not in template_decks],
                                    key=lambda item: (-int(item.get("slide_count") or 0), item.get("path")))[0:1]
            role["uncertainty"].append({"category": "cannot_judge", "field": "role_resolution",
                                       "note": "Multiple decks present; selected target/starting candidates heuristically; review before final build."})
    if template_decks:
        role["target_template"] = {"path": template_decks[0].get("path"), "sha256": template_decks[0].get("sha256")}
    if starting_decks:
        role["starting_deck"] = {"path": starting_decks[0].get("path"), "sha256": starting_decks[0].get("sha256")}
    if role["target_template"] is None and role["starting_deck"] is not None:
        role["target_template"] = copy.deepcopy(role["starting_deck"])
        role["starting_deck"] = None
        role["role_evidence"]["in_place_deck"] = "no distinct target template; existing deck is the template base and in-place edits apply"
    return role
