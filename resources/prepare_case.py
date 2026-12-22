#!/usr/bin/env python3
"""One-command case preparation: inspect real inputs, resolve roles, draft pages.json,
extract starting-deck media and immediately build an honest editable partial deck.

The extractive draft is explicitly marked as a draft; it is never presented as a
finished scientific narrative.  An Agent can edit pages.json and rebuild.
"""
from __future__ import annotations

import argparse
import copy
import json
import math
import re
import sys
from pathlib import Path

from archive_sources import archive
from case_contract import (
    contract_spec, discover_official, discover_roles, load_json, sha256, write_json,
)
from deck_assets import extract as extract_deck_assets
from harbor_case import init_result
from inspect_materials import inspect
from ooxml_deck import open_presentation
from revision_core import compact, needed_lines, norm, numeric_tokens


def resolve_input_path(value, base):
    path = Path(str(value)).expanduser()
    return path if path.is_absolute() else (Path(base) / path).resolve()


def load_inventory(inventory_dir):
    inventory_dir = Path(inventory_dir)
    return {"materials.json": load_json(inventory_dir / "materials.json"),
            "source-pages.json": load_json(inventory_dir / "source-pages.json"),
            "deck-inventory.json": load_json(inventory_dir / "deck-inventory.json")}


def inspect_layouts(deck_path):
    prs = open_presentation(deck_path)
    width, height = prs.slide_width / 914400.0, prs.slide_height / 914400.0
    layouts = []
    for index, layout in enumerate(prs.all_layouts()):
        placeholders = []
        body_area = 0.0
        has_title = has_body = False
        for shape in layout.placeholders:
            ptype = str(getattr(shape.placeholder_format, "type", "")).upper()
            placeholders.append({"name": shape.name, "type": ptype,
                                 "bbox_in": [round(int(shape.left) / 914400.0, 3), round(int(shape.top) / 914400.0, 3),
                                             round(int(shape.width) / 914400.0, 3), round(int(shape.height) / 914400.0, 3)]})
            if "TITLE" in ptype and "SUBTITLE" not in ptype:
                has_title = True
            if any(token in ptype for token in ("BODY", "OBJECT", "SUBTITLE", "TEXT")):
                has_body = True
                body_area = max(body_area, int(shape.width) * int(shape.height) / (914400.0 ** 2))
        layouts.append({"index": index, "name": layout.name, "has_title": has_title, "has_body": has_body,
                        "body_area_sq_in": round(body_area, 3), "placeholders": placeholders})
    return {"width_in": width, "height_in": height, "layouts": layouts}


def choose_auto_layouts(layout_info):
    layouts = layout_info["layouts"]
    if not layouts:
        raise ValueError("Target template contains no actual slide layouts.")
    def title_score(item):
        name = item["name"].casefold()
        score = 0
        if item["has_title"]:
            score += 4
        if item["has_body"]:
            score += 3
        if "title slide" in name or "封面" in name or "标题幻灯片" in name:
            score += 3
        if "section" in name or "节" in name:
            score -= 1
        return score
    def content_score(item):
        name = item["name"].casefold()
        score = 0
        if item["has_title"]:
            score += 4
        if item["has_body"]:
            score += 5
        if any(token in name for token in ("title and content", "标题和内容", "content", "内容", "one content")):
            score += 3
        if any(token in name for token in ("section", "节", "blank", "空白", "picture", "图片")):
            score -= 1
        score += min(item["body_area_sq_in"], 12.0) * 0.15
        return score
    title_layout = max(layouts, key=title_score)
    content_layout = max(layouts, key=content_score)
    return title_layout, content_layout


def split_sentences(text):
    raw = str(text or "")
    result = []
    paragraphs = re.split(r"\n\s*\n", raw)
    candidates = []
    for paragraph in paragraphs:
        paragraph = norm(paragraph)
        if not paragraph:
            continue
        parts = re.split(r"(?<=[.!?。！？；;])\s+|(?<=[。！？；;])", paragraph)
        if len(parts) == 1:
            candidates.append(paragraph)
        else:
            candidates.extend(parts)
    for part in candidates:
        part = norm(part)
        if len(part) >= 24 and part not in result:
            result.append(part)
    return result


def trim_excerpt(text, limit, min_len=16):
    text = norm(text)
    if len(text) <= limit:
        return text
    cut = text[:limit]
    # Prefer a natural boundary without changing the source substring.
    # CJK text has no spaces, so boundaries must not require trailing whitespace;
    # sentence dots must not split decimals such as 72.4.
    result = None
    for pattern in (r"(?<!\d)[.!?](?!\d)|[。！？；;]", r"[,，、:：]", r"\s"):
        matches = [match for match in re.finditer(pattern, cut) if match.start() >= min_len]
        if matches:
            candidate = cut[:matches[-1].start()].rstrip(" ,，、:：;；")
            if len(candidate) >= min_len:
                result = candidate
                break
    if result is None:
        result = cut.rstrip()
    # Never end a claim on a bare numeric fragment (e.g. "本文 120"): drop that clause.
    if re.search(r"[\d%％]$", result) and len(result) < len(text):
        match = re.search(r"^(.*[,，、。；;:\s])[^,，、。；;:\s]*$", result)
        if match:
            candidate = match.group(1).rstrip(" ,，、:：;；")
            if len(candidate) >= min_len:
                result = candidate
    return result


def cjk_ratio(text):
    stripped = re.sub(r"\s+", "", text)
    if not stripped:
        return 0.0
    cjk = sum(1 for char in stripped if "\u4e00" <= char <= "\u9fff")
    return cjk / float(len(stripped))


def title_char_limit(layout, font_pt=30.0):
    """Estimate one-or-more-line title capacity from the real placeholder bbox."""
    placeholder = None
    for item in layout.get("placeholders", []):
        ptype = str(item.get("type", "")).upper()
        if "TITLE" in ptype and "SUBTITLE" not in ptype:
            if placeholder is None or item.get("bbox_in", [0, 0, 0, 0])[2] * item.get("bbox_in", [0, 0, 0, 0])[3] > \
                    placeholder.get("bbox_in", [0, 0, 0, 0])[2] * placeholder.get("bbox_in", [0, 0, 0, 0])[3]:
                placeholder = item
    if not placeholder:
        return 34
    width_in, height_in = placeholder["bbox_in"][2], placeholder["bbox_in"][3]
    usable_w = max(72.0, width_in * 72.0 - 10.0)
    usable_h = max(24.0, height_in * 72.0 - 7.0)
    chars_per_line = usable_w / (0.56 * float(font_pt))
    lines = max(1, int(usable_h / (float(font_pt) * 1.42)))
    return max(10, int(chars_per_line * lines * 0.82))


def pick_heading(page_text, fallback_sentence, max_chars=34):
    lines = [norm(line) for line in str(page_text).splitlines() if 3 <= len(norm(line)) <= 110]
    clean = [line for line in lines if not re.search(r"(?:doi|https?://|©|page \d|arxiv|figure \d)", line, re.I)]
    numbered = [line for line in clean if re.match(r"^(?:\d+(?:\.\d+)*)[.)]?\s+\S", line)]
    for group in (numbered, clean):
        for line in group:
            if len(line.split()) <= 12 or re.match(r"^(?:\d+(?:\.\d+)*)[.)]?\s+\S", line):
                return trim_excerpt(line, max_chars, min_len=6)
    return trim_excerpt(fallback_sentence, max_chars, min_len=10)


def content_slide_from_page(page_number, page_text, occurrence=0, scientific=True, title_limit=34):
    raw_text = str(page_text or "")
    text = norm(raw_text)
    sentences = split_sentences(raw_text)
    if not sentences:
        sentences = [trim_excerpt(text, 320)] if len(text) >= 24 else []
    if not sentences:
        return None
    # Spread the selectable sentences across occurrences of the same source page.
    shift = occurrence % len(sentences)
    ordered = sentences[shift:] + sentences[:shift]
    claim_source = next((item for item in ordered if 50 <= len(item) <= 260), ordered[0])
    claim_limit = 150 if cjk_ratio(claim_source) > 0.25 else 210
    claim = trim_excerpt(claim_source, claim_limit, min_len=20)
    used = {claim}
    bullets = []
    bullet_limit = 70 if cjk_ratio(claim_source) > 0.25 else 125
    for item in ordered:
        if item in used:
            continue
        if len(item) < 20:
            continue
        bullet = trim_excerpt(item, bullet_limit, min_len=14)
        if bullet and bullet not in used:
            bullets.append(bullet)
            used.add(bullet)
        if len(bullets) >= (2 if cjk_ratio(claim_source) > 0.25 else 3):
            break
    if not bullets:
        bullets = [claim]
    # A second independent source sentence for presenter context when available.
    notes_source = next((item for item in ordered if item not in used and len(item) >= 26), None)
    if notes_source is None:
        notes_source = next((item for item in sentences if item not in used), claim)
    notes = ("Presenter guidance: connect this point to the research question and explain the cited context. "
             "Source context: " + trim_excerpt(notes_source, 260, min_len=20))
    title = pick_heading(raw_text, claim, max_chars=title_limit)
    if cjk_ratio(title) > 0.25:
        title = trim_excerpt(title, max(8, int(title_limit * 0.55)), min_len=6)
    if not norm(title) or norm(title) not in text:
        title = trim_excerpt(claim, title_limit, min_len=10)
    evidence = [{"page": page_number, "kind": "text", "verbatim_quote": text[:1600]}]
    return {"title": title, "claim": claim, "bullets": bullets, "notes": notes,
            "scientific": bool(scientific), "evidence": evidence,
            "source_page": page_number, "draft_occurrence": occurrence}


def title_slide_from_pdf(page_text, pdf_name, n_pages, scientific=True, title_limit=56):
    raw_text = str(page_text or "")
    text = norm(raw_text)
    sentences = split_sentences(raw_text)
    first_line = next((norm(line) for line in raw_text.splitlines() if 8 <= len(norm(line)) <= 110), "")
    title = trim_excerpt(first_line or (sentences[0] if sentences else pdf_name), title_limit, min_len=8)
    if cjk_ratio(title) > 0.25:
        title = trim_excerpt(title, max(8, int(title_limit * 0.55)), min_len=6)
    claim_source = next((item for item in sentences
                         if 30 <= len(item) <= 260 and norm(item) != norm(title)),
                        sentences[0] if sentences else title)
    claim_limit = 140 if cjk_ratio(claim_source) > 0.25 else 190
    claim = trim_excerpt(claim_source, claim_limit, min_len=14)
    notes_source = next((item for item in sentences if item != claim_source and len(item) >= 24),
                        "Use this opening page to establish the research question, scope and roadmap.")
    notes = ("Presenter guidance: frame the research problem and state what the audience should retain. "
             "Source context: " + trim_excerpt(notes_source, 240, min_len=16))
    evidence = ([{"page": 1, "kind": "text", "verbatim_quote": text[:1600]}]
                if scientific and text else [])
    return {"title": title, "claim": claim, "bullets": [claim], "notes": notes,
            "scientific": bool(scientific and text), "evidence": evidence, "source_page": 1}


def fallback_pages(n, scientific=False, old_semantics=None):
    pages = []
    for index in range(1, n + 1):
        old = None
        if old_semantics and index <= len(old_semantics.get("slides", [])):
            old = old_semantics["slides"][index - 1]
        title = ""
        if old:
            title = next((sh.get("text", "").strip() for sh in old.get("shapes", [])
                          if "TITLE" in str(sh.get("placeholder", {}).get("type", "")).upper()
                          and "SUBTITLE" not in str(sh.get("placeholder", {}).get("type", "")).upper()
                          and sh.get("text", "").strip()), "")
        if not title:
            title = "Research overview" if index == 1 else "Key point %d" % (index - 1)
        old_texts = [sh.get("text", "").strip() for sh in (old or {}).get("shapes", []) if sh.get("text", "").strip()]
        bullets = [trim_excerpt(item, 100) for item in old_texts[1:3]] if old_texts and len(old_texts) > 1 else []
        pages.append({"title": trim_excerpt(title, 80),
                      "claim": "The available input text could not supply a verified source sentence for this page; this is an explicit incomplete draft.",
                      "bullets": bullets, "notes": "Presenter guidance: replace this fallback with a source-grounded claim before final delivery.",
                      "scientific": False, "evidence": [], "draft_fallback": True})
    return pages


def body_fit_box(layout, font_pt=20.0):
    best = None
    for item in layout.get("placeholders", []):
        ptype = str(item.get("type", "")).upper()
        bbox = item.get("bbox_in", [0, 0, 0, 0])
        if any(token in ptype for token in ("BODY", "OBJECT", "SUBTITLE", "TEXT")):
            area = float(bbox[2]) * float(bbox[3])
            if best is None or area > best[0]:
                best = (area, bbox)
    if not best:
        return 540.0, 300.0
    bbox = best[1]
    return max(72.0, float(bbox[2]) * 72.0 - 9.0), max(44.0, float(bbox[3]) * 72.0 - 7.0)


def fit_bullets(raw_bullets, layout, font_pt=20.0, max_bullets=5, title_page=False):
    """Trim only by removing text; never alter the source words inside a retained excerpt."""
    seen, cleaned = set(), []
    for raw in raw_bullets:
        for line in str(raw or "").splitlines():
            text = norm(line)
            if len(text) < 2:
                continue
            key = compact(text)
            if key in seen:
                continue
            seen.add(key)
            cleaned.append(text)
    if title_page:
        max_bullets = min(max_bullets, 2)
    width_pt, height_pt = body_fit_box(layout, font_pt)
    kept, trimmed = [], []
    used_h = 0.0
    for raw in cleaned:
        if len(kept) >= max_bullets:
            break
        text = raw
        limit = len(text)
        if cjk_ratio(text) > 0.25:
            limit = min(limit, max(24, int((width_pt / font_pt) * 2.4)))
        else:
            limit = min(limit, 180)
        text = trim_excerpt(text, limit, min_len=6)
        def cost(value):
            return needed_lines(value, width_pt, font_pt) * font_pt * 1.42
        while text and used_h + cost(text) > height_pt * 0.92 and len(text) > 8:
            limit = max(8, int(len(text) * 0.82))
            text = trim_excerpt(text, limit, min_len=6)
        if not text or used_h + cost(text) > height_pt * 0.96:
            trimmed.append({"original_chars": len(raw), "kept_chars": 0, "reason": "body capacity"})
            continue
        if text != raw:
            trimmed.append({"original_chars": len(raw), "kept_chars": len(text), "reason": "body capacity"})
        kept.append(text)
        used_h += cost(text)
    # If the layout is tiny, retain one short bullet rather than returning an empty scientific page.
    if cleaned and not kept:
        short = trim_excerpt(cleaned[0], max(24, int(width_pt / font_pt * 0.9)), min_len=6)
        if short:
            kept = [short]
    return kept, trimmed


def extract_old_slides(starting_path):
    from revision_core import deck_semantics
    semantics = deck_semantics(open_presentation(starting_path))
    slides = []
    for slide in semantics.get("slides", []):
        title, texts = "", []
        for shape in slide.get("shapes", []):
            # Paragraph boundaries are scientific bullet structure: never flatten them
            # into one space-joined blob (which merged and dropped old-deck bullets).
            paragraphs = shape.get("paragraphs") or []
            if paragraphs:
                para_texts = [norm("".join(run.get("text", "") for run in paragraph.get("runs", [])))
                              for paragraph in paragraphs]
                # Keep real newlines until the per-line bullet split below; norm() here
                # would collapse paragraph boundaries and merge independent bullets.
                text = "\n".join(item for item in para_texts if item).strip()
            else:
                text = str(shape.get("text", "")).strip()
            if not text:
                continue
            ptype = str((shape.get("placeholder") or {}).get("type", "")).upper()
            if any(token in ptype for token in ("SLIDE_NUMBER", "FOOTER", "DATE", "HEADER")):
                continue
            if "TITLE" in ptype and "SUBTITLE" not in ptype and not title:
                title = norm(text)
            else:
                texts.append(text)
        bullets = []
        for text in texts:
            bullets.extend([norm(line) for line in text.splitlines() if norm(line)])
        notes = slide.get("notes") or ""
        if isinstance(notes, list):
            notes = "\n".join(str(item) for item in notes)
        slides.append({"slide_index": slide.get("slide_index"),
                       "title": title, "bullets": bullets, "notes": norm(notes)})
    return slides


def locate_pdf_evidence(pdf_pages_raw, content_texts):
    """Locate exact full-page quotes. Numeric tokens must each occur on a cited page."""
    if not pdf_pages_raw:
        return [], False, None, 0.0
    pages_norm = [norm(text) for text in pdf_pages_raw]
    content = norm(" ".join(str(item) for item in content_texts if str(item or "").strip()))
    if not content:
        return [], False, None, 0.0
    numbers = []
    for token in numeric_tokens(content):
        token = norm(token)
        if token and token not in numbers:
            numbers.append(token)
    content_words = {word for word in re.findall(r"[A-Za-z\u4e00-\u9fff]{3,}", content.casefold())}
    scores = []
    for index, text in enumerate(pages_norm):
        words = {word for word in re.findall(r"[A-Za-z\u4e00-\u9fff]{3,}", text.casefold())}
        overlap = len(content_words & words)
        scores.append(overlap)
    order = sorted(range(len(pages_norm)), key=lambda index: (-scores[index], index))
    best = order[0] if order else None
    best_score = float(scores[best]) if best is not None else 0.0
    if numbers:
        token_pages, missing = [], []
        for token in numbers:
            found = [index for index, text in enumerate(pages_norm) if token in text]
            if not found:
                missing.append(token)
            else:
                token_pages.append(found)
        chosen = set()
        if best is not None and best_score > 0:
            chosen.add(best)
        for found in token_pages:
            if found:
                chosen.add(max(found, key=lambda index: (scores[index], -index)))
        if not missing and chosen:
            evidence = [{"page": index + 1, "kind": "text", "verbatim_quote": pages_norm[index]}
                        for index in sorted(chosen)]
            return evidence, True, min(chosen) + 1, best_score
        # Keep a factual page quote as context but do not claim numeric provenance.
        if best is not None and best_score > 0:
            return ([{"page": best + 1, "kind": "text", "verbatim_quote": pages_norm[best]}],
                    False, best + 1, best_score)
        return [], False, None, best_score
    if best is not None and best_score >= 1:
        return ([{"page": best + 1, "kind": "text", "verbatim_quote": pages_norm[best]}],
                True, best + 1, best_score)
    return [], False, None, best_score


def clean_speaker_notes(raw_notes, visible_texts, fallback_context):
    visible = compact(" ".join(str(item) for item in visible_texts))
    notes = norm(raw_notes)
    if not notes:
        notes = "Presenter guidance: explain the cited context and transition to the next page. Source context: " + trim_excerpt(fallback_context or "See the cited source page.", 180, min_len=12)
    if compact(notes) in visible or any(compact(norm(line)) in visible for line in notes.split(".") if len(norm(line)) >= 8):
        notes = "Presenter guidance: " + notes
    return notes


def old_deck_page_specs(old_count, target_count):
    if old_count <= target_count:
        specs = [{"group": [index]} for index in range(1, old_count + 1)]
        specs.extend({"group": [], "expand": True} for _ in range(target_count - old_count))
        return specs
    if target_count == 1:
        return [{"group": [1]}]
    specs = [{"group": [1]}]
    middle = list(range(2, old_count))
    if target_count == 2:
        specs.append({"group": middle + [old_count]})
        return specs
    buckets = [[] for _ in range(target_count - 2)]
    for position, index in enumerate(middle):
        bucket = min(len(buckets) - 1, int(position * len(buckets) / max(1, len(middle))))
        buckets[bucket].append(index)
    for bucket in buckets:
        specs.append({"group": bucket})
    specs.append({"group": [old_count]})
    return specs


def old_deck_pages(starting_path, target_count, pdf_pages_raw, title_layout, content_layout,
                   title_limit, content_limit, pdf_name="source PDF"):
    old_slides = extract_old_slides(starting_path)
    old_count = len(old_slides)
    if old_count == 0:
        return None
    specs = old_deck_page_specs(old_count, target_count)
    pages, merged_exclusions, occurrences = [], [], {}
    pdf_cursor = 1
    for target_index, spec in enumerate(specs, 1):
        group = spec.get("group", [])
        if spec.get("expand"):
            extra = None
            while pdf_cursor < len(pdf_pages_raw):
                candidate = pdf_cursor + 1
                pdf_cursor += 1
                occurrence = occurrences.get(candidate, 0)
                occurrences[candidate] = occurrence + 1
                extra = content_slide_from_page(candidate, pdf_pages_raw[candidate - 1], occurrence, True,
                                                title_limit=content_limit)
                if extra is not None:
                    break
            if extra is None:
                extra = {"title": "Additional evidence" if target_index > 1 else pdf_name,
                         "claim": "The available source and starting deck did not supply a mapped slide for this position; this is an explicit incomplete draft.",
                         "bullets": [], "notes": "Presenter guidance: replace this explicit fallback with a verified claim before delivery.",
                         "scientific": False, "evidence": [], "draft_fallback": True}
            extra["layout"] = {"name": title_layout["name"] if target_index == 1 else content_layout["name"]}
            extra["from_source_slide"] = None
            pages.append(extra)
            continue
        slides = [old_slides[index - 1] for index in group if 1 <= index <= old_count]
        first = slides[0]
        raw_title = norm(first.get("title") or (first.get("bullets") or [""])[0] or "Research overview")
        effective_title_limit = title_limit
        if cjk_ratio(raw_title) > 0.25:
            effective_title_limit = max(8, int(title_limit * 0.55))
        title = trim_excerpt(raw_title, effective_title_limit, min_len=6)
        raw_bullets, raw_notes = [], []
        for slide in slides:
            raw_bullets.extend(slide.get("bullets", []))
            if slide.get("notes"):
                raw_notes.append(slide["notes"])
        # The old title must never reappear as a visible bullet (dedupe by normalized text).
        raw_bullets = [item for item in raw_bullets if norm(item) and norm(item) != raw_title]
        layout = title_layout if target_index == 1 else content_layout
        bullets, trims = fit_bullets(raw_bullets, layout, 20.0, max_bullets=5, title_page=(target_index == 1))
        # Claim must add information beyond the title, especially on the cover.
        claim_candidates = [item for item in bullets if norm(item) != raw_title and norm(item) != norm(title)]
        claim_source = next((item for item in claim_candidates
                             if len(item) >= (12 if cjk_ratio(item) > 0.25 else 24)),
                            claim_candidates[0] if claim_candidates else raw_title)
        claim = trim_excerpt(claim_source, 190 if cjk_ratio(claim_source) <= 0.25 else 110, min_len=8)
        if target_index == 1:
            # Cover: the claim becomes the subtitle/lead, so do not also repeat it as a bullet.
            bullets = [item for item in bullets if item is not claim_source]
        visible = [title] + bullets
        raw_note_text = " ".join(raw_notes)
        notes_context = raw_note_text or claim
        notes = clean_speaker_notes(raw_note_text, visible, notes_context)
        evidence, page_scientific, source_page, match_score = locate_pdf_evidence(
            pdf_pages_raw, visible + [claim] + ([raw_note_text] if raw_note_text else []))
        page = {"title": title, "claim": claim, "bullets": bullets, "notes": notes,
                "scientific": bool(page_scientific and evidence), "evidence": evidence,
                "source_page": source_page, "from_source_slide": group[0],
                "draft_notes": {"content_source": "starting_deck",
                                "original_title": raw_title,
                                "title_trimmed": title != raw_title,
                                "bullets_raw_count": len(raw_bullets),
                                "bullets_kept_count": len(bullets),
                                "bullet_trims": trims,
                                "pdf_evidence_token_overlap": match_score}}
        # content_mode mirrors whether the old slide's science survived verbatim.
        unchanged_science = (title == raw_title and bullets == raw_bullets and not trims)
        page["content_mode"] = "keep" if unchanged_science and len(group) == 1 else "edit"
        if len(group) > 1:
            page["merged_source_slides"] = group[1:]
            page["draft_notes"]["merged_source_slides"] = group[1:]
            merged_exclusions.extend({"slide_index": index, "target_page": target_index,
                                      "reason": "Merged into target page %d with its scientific content carried in the visible text/notes." % target_index}
                                     for index in group[1:])
        if not page["evidence"]:
            page["scientific"] = False
        pages.append(page)
    return pages, merged_exclusions[:], old_count


def _image_groups(manifest, slide_count):
    groups = {}
    for asset in manifest.get("assets", []):
        if asset.get("asset_type", "image") != "image":
            continue
        bbox = asset.get("original_bbox_emu") or [0, 0, 1, 1]
        area = int(bbox[2]) * int(bbox[3])
        if area <= 0:
            continue
        slide_index = int(asset.get("slide_index") or 1)
        groups.setdefault(slide_index, []).append((area, asset))
    result = {}
    for slide_index, items in groups.items():
        items.sort(key=lambda pair: pair[0], reverse=True)
        # Keep up to two largest real images per source slide; ignore tiny decorative icons (<2% of slide).
        chosen = [asset for area, asset in items[:2]]
        result[slide_index] = chosen
    return result


def _all_asset_groups(manifest):
    groups = {}
    for asset in manifest.get("assets", []):
        bbox = asset.get("original_bbox_emu") or [0, 0, 1, 1]
        area = int(bbox[2]) * int(bbox[3])
        if area <= 0:
            continue
        slide_index = int(asset.get("slide_index") or 1)
        groups.setdefault(slide_index, []).append((area, asset))
    result = {}
    for slide_index, items in groups.items():
        items.sort(key=lambda pair: pair[0], reverse=True)
        # Preserve at most two large real objects per old slide (figure/chart), not tiny icons.
        result[slide_index] = [asset for area, asset in items[:2]]
    return result


def content_top_from_layout(layout, height):
    title_bottom = 0.0
    for placeholder in layout.get("placeholders", []):
        ptype = str(placeholder.get("type", "")).upper()
        bbox = placeholder.get("bbox_in", [0, 0, 0, 0])
        if "TITLE" in ptype and "SUBTITLE" not in ptype:
            title_bottom = max(title_bottom, float(bbox[1]) + float(bbox[3]))
    return max(height * 0.18, title_bottom + 0.14)


def attach_images(pages, manifest, layout_info, content_layout=None):
    if not manifest or not manifest.get("assets"):
        return []
    groups = _all_asset_groups(manifest)
    if not groups:
        return []
    width, height = layout_info["width_in"], layout_info["height_in"]
    margin_x = max(0.45, width * 0.05)
    top = content_top_from_layout(content_layout or {}, height)
    bottom_margin = max(0.55, height * 0.085)
    usable_h = max(1.2, height - top - bottom_margin)
    gap = max(0.16, width * 0.014)
    body_w = max(2.6, width * 0.44)
    image_x = margin_x + body_w + gap
    image_w = max(1.5, width - margin_x - image_x)
    attached = []
    source_slides = sorted(groups)
    target_count = len(pages)
    explicit_map = {}
    for page_index, page in enumerate(pages, 1):
        source_index = page.get("from_source_slide")
        if isinstance(source_index, int) and source_index > 0:
            explicit_map.setdefault(source_index, page_index)
        for merged in page.get("merged_source_slides", []) or []:
            if isinstance(merged, int) and merged > 0:
                explicit_map.setdefault(merged, page_index)
    for source_order, source_slide in enumerate(source_slides):
        if explicit_map:
            target_index = explicit_map.get(source_slide)
            if target_index is None:
                # Image belongs to an old slide whose content was not mapped; do not silently
                # attach it to an unrelated target page.
                continue
        elif target_count <= 1:
            target_index = 1
        elif len(source_slides) == target_count:
            target_index = source_slide
        else:
            target_index = 2 + int(round(source_order * max(0, target_count - 2) / max(1, len(source_slides) - 1)))
            target_index = max(2, min(target_count, target_index))
        page = pages[target_index - 1]
        if target_index == 1:
            continue  # keep cover uncluttered; cover images may be decorative/template chrome
        assets = groups[source_slide]
        if len(assets) == 1:
            rects = [[image_x, top, image_w, usable_h]]
        else:
            half = (usable_h - 0.14) / 2.0
            rects = [[image_x, top, image_w, half], [image_x, top + half + 0.14, image_w, half]]
        page_images = []
        page_charts = page.setdefault("charts", [])
        for asset, rect in zip(assets, rects):
            if asset.get("asset_type") == "chart":
                page_charts.append({
                    "source_deck": manifest.get("deck_path"), "source_deck_sha256": manifest.get("deck_sha256"),
                    "source_slide_index": asset.get("slide_index"), "source_shape_id": asset.get("shape_id"),
                    "source_chart_part": asset.get("chart_part"),
                    "rect_in": [round(x, 4) for x in rect],
                    "source_aspect_ratio": asset.get("source_aspect_ratio"),
                    "source": {"kind": "starting_deck_native_chart", "deck_path": manifest.get("deck_path"),
                               "deck_sha256": manifest.get("deck_sha256"), "slide_index": asset.get("slide_index"),
                               "shape_id": asset.get("shape_id"), "shape_name": asset.get("shape_name"),
                               "chart_part": asset.get("chart_part"),
                               "original_bbox_emu": asset.get("original_bbox_emu")},
                })
            elif asset.get("image_path") or asset.get("asset_path"):
                page_images.append({
                    "image_path": asset.get("asset_path"), "image_sha256": asset["sha256"],
                    "rect_in": [round(x, 4) for x in rect],
                    "source_aspect_ratio": asset.get("source_aspect_ratio"),
                    "source": {"kind": "starting_deck_media", "deck_path": manifest.get("deck_path"),
                               "deck_sha256": manifest.get("deck_sha256"), "slide_index": asset.get("slide_index"),
                               "shape_id": asset.get("shape_id"), "shape_name": asset.get("shape_name"),
                               "original_bbox_emu": asset.get("original_bbox_emu")},
                })
        page["images"] = page_images
        page["body_rect_in"] = [round(margin_x, 4), round(top, 4), round(body_w, 4), round(usable_h, 4)]
        attached.append({"target_page": target_index, "source_slide": source_slide,
                         "count": len(page_images) + len(page_charts),
                         "images": len(page_images), "charts": len(page_charts)})
    return attached


def draft_pages(case, task_text, inventory, work, force=False):
    work = Path(work)
    inspection = work / "inspection"
    if not inspection.is_dir() or not (inspection / "materials.json").is_file():
        raise ValueError("Inspection directory must be prepared before drafting pages: " + str(inspection))
    inv = load_inventory(inspection)
    roles = discover_roles(case, inv, task_text)
    write_json(work / "roles.json", roles)
    # Explicit role overrides from the case are already resolved; check real files exist.
    source_pdf = None
    if roles.get("source_pdf") and roles["source_pdf"].get("path"):
        candidate = Path(roles["source_pdf"]["path"])
        if candidate.is_file():
            source_pdf = candidate
    if source_pdf is None:
        pdfs = inv["source-pages.json"].get("pdfs", [])
        if pdfs:
            source_pdf = Path(pdfs[0]["path"])
    target_info = roles.get("target_template")
    starting_info = roles.get("starting_deck")
    target_path = Path(target_info["path"]) if target_info and target_info.get("path") and Path(target_info["path"]).is_file() else None
    starting_path = Path(starting_info["path"]) if starting_info and starting_info.get("path") and Path(starting_info["path"]).is_file() else None
    if target_path is None and starting_path is not None:
        target_path = starting_path
        starting_path = None
    if target_path is None:
        raise ValueError("No actual PPTX/POTX target template or starting deck was discovered.")
    official, off_sources, off_uncertainties = discover_official(case, task_text)
    layout_info = inspect_layouts(target_path)
    title_layout, content_layout = choose_auto_layouts(layout_info)
    title_slide_title_limit = title_char_limit(title_layout, 30.0)
    content_title_limit = title_char_limit(content_layout, 30.0)
    if official.get("target_slide_count") is None:
        if starting_path is not None:
            old_info = next((item for item in inv["deck-inventory.json"].get("presentations", [])
                             if Path(item.get("path", "")).resolve() == starting_path.resolve()), None)
            if old_info and int(old_info.get("slide_count") or 0) > 0:
                official["target_slide_count"] = int(old_info["slide_count"])
                off_sources["target_slide_count"] = "fallback_from_starting_deck_slide_count"
            else:
                official["target_slide_count"] = 8
                off_sources["target_slide_count"] = "fallback_estimate_8"
        else:
            official["target_slide_count"] = 8
            off_sources["target_slide_count"] = "fallback_estimate_8"
        off_uncertainties.append({"category": "cannot_judge", "field": "official.target_slide_count",
                                  "note": "Fallback slide count %d requires Agent review." % official["target_slide_count"]})
    n = int(official["target_slide_count"])
    if n < 1 or n > 100:
        raise ValueError("target_slide_count is outside a sane 1..100 range.")
    # Source PDF text extraction and extractive draft.
    pages = []
    scientific = False
    pdf_pages_raw = []
    pdf_pages = []
    if source_pdf and source_pdf.is_file():
        try:
            from pdf_tools import PDFDocument
            doc = PDFDocument(str(source_pdf))
            pdf_pages_raw = [str(doc[index].text()) for index in range(len(doc))]
            pdf_pages = [norm(text) for text in pdf_pages_raw]
            doc.close()
            scientific = any(len(text) >= 80 for text in pdf_pages)
        except Exception as exc:
            off_uncertainties.append({"category": "tool_error", "field": "source_pdf",
                                      "note": "PDF text extraction failed; fallback pages used: %s" % exc})
    old_semantics = None
    merged_source_exclusions = []
    draft_method = "extractive source-PDF draft + starting-deck media inventory (not a finished narrative)"
    old_deck_draft = None
    if starting_path is not None and starting_path.is_file():
        try:
            probe = extract_old_slides(starting_path)
            if probe and any(item.get("title") or item.get("bullets") for item in probe):
                old_deck_draft = old_deck_pages(
                    starting_path, n, pdf_pages_raw, title_layout, content_layout,
                    title_slide_title_limit, content_title_limit, pdf_name=source_pdf.name if source_pdf else "source deck")
        except Exception as exc:
            off_uncertainties.append({"category": "tool_error", "field": "starting_deck_content",
                                      "note": "Starting-deck content extraction failed; PDF draft/fallback will be used: %s" % exc})
    if old_deck_draft is not None:
        pages, merged_source_exclusions, old_slide_count = old_deck_draft
        draft_method = "starting-deck content adaptation into target layouts + exact PDF page evidence (extractive draft)"
        # Record whether source-deck content was actually migrated.
        migrated = sum(1 for page in pages if page.get("from_source_slide"))
        off_sources["starting_deck_content_migration"] = "%d of %d old slides mapped to target pages" % (migrated, old_slide_count)
    else:
        if scientific:
            pages.append(title_slide_from_pdf(pdf_pages_raw[0], source_pdf.name, len(pdf_pages_raw), True,
                                              title_limit=title_slide_title_limit))
            usable_pages = [i for i, text in enumerate(pdf_pages) if len(text) >= 80]
            if not usable_pages:
                usable_pages = list(range(len(pdf_pages)))
            # Prefer starting after a cover-like first page when enough pages exist.
            content_pool = usable_pages[1:] if len(usable_pages) > max(1, n - 1) and len(usable_pages) > 2 else usable_pages
            if not content_pool:
                content_pool = usable_pages
            occurrences = {}
            for index in range(1, n):
                if not content_pool:
                    break
                slot = int(round((index - 1) * (len(content_pool) - 1) / max(1, n - 2))) if n > 2 else 0
                slot = max(0, min(len(content_pool) - 1, slot))
                page_number = content_pool[slot] + 1
                occurrence = occurrences.get(page_number, 0)
                occurrences[page_number] = occurrence + 1
                slide = content_slide_from_page(page_number, pdf_pages_raw[page_number - 1], occurrence, True,
                                                title_limit=content_title_limit)
                if slide is None:
                    continue
                pages.append(slide)
        if len(pages) < n:
            # Fallback uses old deck text when possible; marks scientific false honestly.
            if starting_path is not None:
                try:
                    from revision_core import deck_semantics
                    old_semantics = deck_semantics(open_presentation(starting_path))
                except Exception:
                    old_semantics = None
            fallback = fallback_pages(n, False, old_semantics)
            while len(pages) < n:
                pages.append(fallback[len(pages)])
    pages = pages[:n]
    for index, page in enumerate(pages):
        page["id"] = "p%02d" % (index + 1)
        page.setdefault("evidence", [])
        page.setdefault("scientific", False)
        # Every auto-drafted page is a candidate, not a curated result. The Agent must
        # verify it against the actual source and clear this flag before `complete`.
        page.setdefault("needs_source_review", True)
        page.setdefault("source_review_note",
                        "Auto-extractive draft: confirm title/claim/bullets/notes against the actual source page(s), "
                        "check every number/unit in the bound evidence, then set needs_source_review=false.")
        page.setdefault("images", [])
        page.setdefault("layout", {"name": title_layout["name"]} if index == 0 else {"name": content_layout["name"]})
    attached = []
    manifest = None
    if starting_path is not None and target_path.resolve() != starting_path.resolve():
        try:
            manifest, manifest_path = extract_deck_assets(starting_path, work / "deck-assets")
            attached = attach_images(pages, manifest, layout_info, content_layout)
        except Exception as exc:
            off_uncertainties.append({"category": "tool_error", "field": "starting_deck_media",
                                      "note": "Starting-deck media extraction failed; pages continue without old images: %s" % exc})
    pages_payload = {
        "schema": "academic-ppt-pages/1",
        "case_id": str(case.get("case_id", case.get("id", ""))),
        "draft": True,
        "draft_method": draft_method,
        "source_pdf": str(source_pdf) if source_pdf else None,
        "target_template": str(target_path),
        "starting_deck": str(starting_path) if starting_path else None,
        "official": official,
        "official_sources": off_sources,
        "source_page_count": len(pdf_pages_raw),
        "layout_inventory": layout_info,
        "attached_images": attached,
        "merged_source_slides": merged_source_exclusions,
        "pages": pages,
        "uncertainty": off_uncertainties,
        "reason": "Automated content-preserving extractive draft from actual source/starting deck into target layouts; Agent must review narrative, evidence and visual fit before final delivery.",
        "agent_next": ("1) Read the actual source PDF/starting deck and this draft. 2) Curate pages.json: establish the "
                       "research-question/methods/results/limitations/conclusion main line, cover required page types, "
                       "keep one bounded claim and at most five concise bullets per page, replace weak evidence with exact "
                       "contiguous source quotes, preserve every number/unit/figure label. 3) Set draft=false and clear "
                       "needs_source_review on every page you actually checked. 4) Run build_pages.py --replace. "
                       "5) Open EVERY rendered PNG, then harbor_case.py review with --note and every --reviewed-file; "
                       "finalize only after that. Auto draft + auto render is never completion."),
        "runtime_policy": "Prepare once, curate once, build once; stop new work by 700 s and reserve at least 180 s for export and every-page review within the 900 s case budget.",
    }
    pages_path = work / "pages.json"
    if pages_path.is_file() and not force:
        # Preserve Agent edits; write a separate draft for inspection.
        write_json(work / "pages-draft.json", pages_payload)
        return pages_payload, pages_path, work / "pages-draft.json", roles
    write_json(pages_path, pages_payload)
    return pages_payload, pages_path, pages_path, roles


def prepare(case_path, task_path, work, out, input_dir=None, force=False, build=False, archive_sources_flag=True):
    case_path, task_path, work, out = (Path(case_path).resolve(), Path(task_path).resolve(),
                                       Path(work).resolve(), Path(out).resolve())
    work.mkdir(parents=True, exist_ok=True)
    out.mkdir(parents=True, exist_ok=True)
    profile = {"status": "preparing", "case": str(case_path), "task": str(task_path), "work": str(work), "out": str(out)}
    inspection = work / "inspection"
    if not (inspection / "materials.json").is_file() or force:
        summary = inspect(case_path, task_path, input_dir, inspection)
        profile["inspection"] = summary.get("status")
    else:
        profile["inspection"] = "reused_existing_inventory"
    if archive_sources_flag and not (work / "sources").is_dir():
        try:
            archive(inspection, work / "sources")
            profile["archive"] = "preserved_original_inputs"
        except Exception as exc:
            profile["archive"] = "not_created: " + str(exc)
    # Always create an honest skeleton before expensive work.
    init_result(case_path, task_path, out)
    profile["partial_result"] = "result.json initialized early"
    case = load_json(case_path)
    task_text = task_path.read_text(encoding="utf-8-sig")
    pages_payload, pages_path, selected_path, roles = draft_pages(case, task_text, None, work, force=force)
    profile.update({"pages": str(selected_path), "slide_count": len(pages_payload["pages"]),
                    "roles": str(work / "roles.json"), "draft": True,
                    "agent_next": pages_payload.get("agent_next"),
                    "runtime_policy": pages_payload.get("runtime_policy")})
    if build:
        from build_pages import build as build_pages
        build_result = build_pages(pages_path, work, out, case_path=case_path, task_path=task_path,
                                   replace=True, quiet=False)
        profile.update({"build_status": build_result.get("status"), "build_case_status": build_result.get("case_status"),
                        "contract_complete": build_result.get("contract_complete")})
    profile["status"] = "prepared"
    write_json(work / "prepare-report.json", profile)
    print(json.dumps(profile, ensure_ascii=False))
    return profile


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", default="/input/case.json", type=Path)
    parser.add_argument("--task", default="/input/task.md", type=Path)
    parser.add_argument("--work", default="/app/work", type=Path)
    parser.add_argument("--out", default="/app/output", type=Path)
    parser.add_argument("--input-dir", type=Path)
    parser.add_argument("--force", action="store_true", help="Re-inspect and overwrite pages.json (Agent edits are lost).")
    parser.add_argument("--no-build", action="store_true", help="(Legacy no-op) Draft only is now the default.")
    parser.add_argument("--build", action="store_true",
                        help="Also build/render immediately. Result still stays partial until Agent curation and every-page visual review.")
    args = parser.parse_args()
    try:
        profile = prepare(args.case, args.task, args.work, args.out, input_dir=args.input_dir,
                          force=args.force, build=bool(args.build) and not args.no_build)
        return 0
    except Exception as exc:
        print("PREPARE CASE FAILED: " + str(exc), file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
