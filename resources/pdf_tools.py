#!/usr/bin/env python3
"""Poppler-backed PDF evidence and rendering primitives (standard library only).

All geometry passed to/from this module is in PDF points, top-left origin, matching
Poppler's -bbox output.  Clip rendering records its integer output-pixel window;
replaying the same command and comparing SHA-256 is part of figure verification.
"""
from __future__ import annotations

import math
import os
import re
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from pathlib import Path

from png_tools import image_metrics, read_png

TOOLS = ("pdftotext", "pdfinfo", "pdftoppm", "pdftocairo", "pdffonts", "pdfimages")


class PDFError(ValueError):
    pass


def tool_path(name, explicit=None):
    """Discover a system executable without bundled/private absolute paths."""
    if name not in TOOLS:
        raise PDFError("Unknown Poppler tool: " + str(name))
    if explicit:
        candidate = Path(explicit).expanduser()
        if candidate.is_file():
            return str(candidate.resolve())
        return None
    env_name = "POPPLER_" + name.upper()
    configured = os.environ.get(env_name)
    if configured:
        candidate = Path(configured).expanduser()
        return str(candidate.resolve()) if candidate.is_file() else None
    found = shutil.which(name)
    return str(Path(found).resolve()) if found else None


def tool_inventory():
    return {name: tool_path(name) for name in TOOLS}


def _decode(raw):
    return raw.decode("utf-8", "replace")


def run_process(argv, timeout=120, cwd=None):
    """Run with byte streams; never inherit a locale's text encoding."""
    try:
        proc = subprocess.run([str(x) for x in argv], stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                              timeout=timeout, cwd=str(cwd) if cwd else None)
    except (OSError, subprocess.SubprocessError) as exc:
        raise PDFError("Could not execute %s: %s" % (argv[0], exc))
    if proc.returncode != 0:
        detail = _decode(proc.stderr).strip() or _decode(proc.stdout).strip() or "exit code %s" % proc.returncode
        raise PDFError("%s failed: %s" % (Path(str(argv[0])).name, detail))
    return proc


@dataclass(frozen=True)
class Rect:
    x0: float
    y0: float
    x1: float
    y1: float

    @property
    def width(self):
        return self.x1 - self.x0

    @property
    def height(self):
        return self.y1 - self.y0

    @property
    def is_empty(self):
        return self.width <= 0 or self.height <= 0

    def values(self):
        return [self.x0, self.y0, self.x1, self.y1]


def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _number(element, key):
    return float(element.attrib[key])


class PDFPage:
    def __init__(self, document, number, width, height, rotation=0, label=None, crop_box=None):
        self.document = document
        self.number = number
        self.rotation = rotation
        self.label = label or str(number)
        self.rect = Rect(0.0, 0.0, float(width), float(height))
        self.crop_box = crop_box or self.rect
        self._bbox = None

    def _load_bbox(self):
        if self._bbox is not None:
            return self._bbox
        exe = tool_path("pdftotext")
        if not exe:
            raise PDFError("pdftotext is required for real PDF-point bbox evidence but was not found on PATH.")
        with tempfile.TemporaryDirectory(prefix="pdf-bbox-") as temp:
            output = Path(temp) / "page.xhtml"
            run_process([exe, "-f", self.number, "-l", self.number, "-bbox-layout",
                         str(self.document.path), str(output)], timeout=self.document.timeout)
            try:
                root = ET.parse(output).getroot()
            except (OSError, ET.ParseError) as exc:
                raise PDFError("Cannot parse pdftotext -bbox-layout output for page %s: %s" % (self.number, exc))
        pages = [x for x in root.iter() if _local(x.tag) == "page"]
        if len(pages) != 1:
            raise PDFError("pdftotext returned no unique page bbox tree for page %s." % self.number)
        page = pages[0]
        lines, words = [], []
        for element in page.iter():
            if _local(element.tag) == "word":
                try:
                    box = [_number(element, k) for k in ("xMin", "yMin", "xMax", "yMax")]
                except (KeyError, ValueError):
                    continue
                text = "".join(element.itertext())
                if text:
                    words.append({"text": text, "bbox": box})
            elif _local(element.tag) == "line":
                line_words = []
                for word in element.iter():
                    if _local(word.tag) != "word":
                        continue
                    try:
                        box = [_number(word, k) for k in ("xMin", "yMin", "xMax", "yMax")]
                    except (KeyError, ValueError):
                        continue
                    text = "".join(word.itertext())
                    if text:
                        line_words.append({"text": text, "bbox": box})
                if line_words:
                    lines.append({"text": " ".join(x["text"] for x in line_words),
                                  "bbox": _union([x["bbox"] for x in line_words]), "words": line_words})
        self._bbox = {"lines": lines, "words": words,
                      "width": float(page.attrib.get("width", self.rect.width)),
                      "height": float(page.attrib.get("height", self.rect.height))}
        return self._bbox

    def text(self):
        return self.document.page_texts[self.number - 1]

    def get_text(self, mode="text", clip=None, sort=True):
        if mode not in ("text", "blocks", "dict"):
            raise PDFError("Unsupported PDF text mode: " + str(mode))
        data = self._load_bbox()
        lines = data["lines"]
        if clip is not None:
            lines = [line for line in lines if any(_center_inside(w["bbox"], clip) for w in line["words"])]
        if sort:
            lines = sorted(lines, key=lambda line: (round(line["bbox"][1], 2), line["bbox"][0]))
        if mode == "text":
            return "\n".join(line["text"] for line in lines) + ("\n" if lines else "")
        blocks = []
        for line in lines:
            spans = []
            for word in line["words"]:
                spans.append({"text": word["text"], "bbox": word["bbox"],
                              # Word boxes are evidence geometry, not font-point claims.
                              "size": max(0.0, word["bbox"][3] - word["bbox"][1]),
                              "size_kind": "word_bbox_height"})
            blocks.append({"type": 0, "bbox": line["bbox"], "text": line["text"],
                           "lines": [{"bbox": line["bbox"], "spans": spans}],
                           "max_text_bbox_height_pt": max(w["bbox"][3] - w["bbox"][1] for w in line["words"])})
        return blocks if mode == "blocks" else {"blocks": blocks}

    def text_blocks(self):
        records = []
        for block in self._load_bbox()["lines"]:
            records.append({"bbox": [round(x, 3) for x in block["bbox"]], "text": block["text"],
                            "max_font_size": None,
                            "max_text_bbox_height_pt": round(max(w["bbox"][3] - w["bbox"][1] for w in block["words"]), 3)})
        return records

    def clipped_text(self, bbox):
        return self.get_text("text", clip=Rect(*[float(x) for x in bbox]))

    def word_heights(self, bbox):
        clip = Rect(*[float(x) for x in bbox])
        return [w["bbox"][3] - w["bbox"][1] for w in self._load_bbox()["words"]
                if w["text"].strip() and _center_inside(w["bbox"], clip)]

    def render_clip(self, bbox, dpi, output):
        if self.rotation % 360:
            raise PDFError("Clipping rotated PDF page %s is not assumed; use an unrotated, verified source or normalize it explicitly." % self.number)
        clip = Rect(*[float(x) for x in bbox])
        if not valid_bbox(bbox, self.rect):
            raise PDFError("Invalid or out-of-page source_bbox on page %s." % self.number)
        scale = float(dpi) / 72.0
        # Use half-open integer output pixels.  These values are recorded in gold.
        x = int(math.floor(clip.x0 * scale + 0.5))
        y = int(math.floor(clip.y0 * scale + 0.5))
        right = int(math.floor(clip.x1 * scale + 0.5))
        bottom = int(math.floor(clip.y1 * scale + 0.5))
        width, height = right - x, bottom - y
        if width < 1 or height < 1:
            raise PDFError("PDF clip becomes empty at %s DPI." % dpi)
        exe = tool_path("pdftocairo") or tool_path("pdftoppm")
        if not exe:
            raise PDFError("pdftocairo/pdftoppm is required for real PNG source clips; none found on PATH.")
        output = Path(output)
        output.parent.mkdir(parents=True, exist_ok=True)
        prefix = output.with_suffix("")
        command = [exe, "-png", "-singlefile", "-f", self.number, "-l", self.number,
                   "-r", _format_number(dpi), "-x", x, "-y", y, "-W", width, "-H", height,
                   str(self.document.path), str(prefix)]
        run_process(command, timeout=self.document.timeout)
        generated = prefix.with_suffix(".png")
        if generated != output:
            if not generated.is_file():
                raise PDFError("Poppler reported success but produced no clip PNG.")
            generated.replace(output)
        if not output.is_file():
            raise PDFError("Poppler produced no PNG at the requested path.")
        image = read_png(output)
        metrics = image_metrics(image)
        return {"path": output, "width": image["width"], "height": image["height"],
                "dpi": float(dpi), "clip_pixels": [x, y, width, height],
                "pdf_bbox": [float(v) for v in bbox], "png_metrics": metrics}

    def raster(self, output, scale=1.7):
        exe = tool_path("pdftocairo") or tool_path("pdftoppm")
        if not exe:
            raise PDFError("pdftocairo/pdftoppm is required for page PNG preview rendering.")
        output = Path(output)
        output.parent.mkdir(parents=True, exist_ok=True)
        prefix = output.with_suffix("")
        dpi = float(scale) * 72.0
        run_process([exe, "-png", "-singlefile", "-f", self.number, "-l", self.number,
                     "-r", _format_number(dpi), str(self.document.path), str(prefix)], timeout=self.document.timeout)
        generated = prefix.with_suffix(".png")
        if generated != output:
            if not generated.is_file():
                raise PDFError("Poppler page rendering produced no PNG.")
            generated.replace(output)
        image = read_png(output)
        return {"path": output, "width": image["width"], "height": image["height"], "dpi": dpi}


def _format_number(value):
    return ("%.6f" % float(value)).rstrip("0").rstrip(".")


def _center_inside(box, clip):
    return clip.x0 - .01 <= (box[0] + box[2]) / 2 <= clip.x1 + .01 and clip.y0 - .01 <= (box[1] + box[3]) / 2 <= clip.y1 + .01


def _union(boxes):
    return [min(x[0] for x in boxes), min(x[1] for x in boxes),
            max(x[2] for x in boxes), max(x[3] for x in boxes)]


def valid_bbox(bbox, rect):
    try:
        if not isinstance(bbox, (list, tuple)) or len(bbox) != 4:
            return False
        box = Rect(*[float(x) for x in bbox])
        values = box.values()
        return all(math.isfinite(x) for x in values) and not box.is_empty and box.x0 >= rect.x0 - .01 and box.y0 >= rect.y0 - .01 and box.x1 <= rect.x1 + .01 and box.y1 <= rect.y1 + .01
    except (TypeError, ValueError, OverflowError):
        return False


class PDFDocument:
    def __init__(self, path, timeout=120):
        self.path = Path(path).resolve()
        self.timeout = timeout
        if not self.path.is_file():
            raise PDFError("PDF input is missing: %s" % self.path)
        info_exe = tool_path("pdfinfo")
        text_exe = tool_path("pdftotext")
        if not info_exe or not text_exe:
            raise PDFError("System Poppler pdfinfo and pdftotext are required on PATH; PDF evidence was not guessed.")
        info_proc = run_process([info_exe, "-box", str(self.path)], timeout=timeout)
        info = _decode(info_proc.stdout)
        self.pdfinfo_text = info
        encrypted = re.search(r"^Encrypted:\s*(\S+)", info, re.M)
        self.needs_pass = bool(encrypted and encrypted.group(1).lower().startswith("yes"))
        if self.needs_pass:
            raise PDFError("Source PDF requires a password or is encrypted.")
        match = re.search(r"^Pages:\s*(\d+)", info, re.M)
        if not match or int(match.group(1)) < 1:
            raise PDFError("Source PDF has no readable pages.")
        count = int(match.group(1))
        detailed = _decode(run_process([info_exe, "-f", 1, "-l", count, "-box", str(self.path)], timeout=timeout).stdout)
        self.pdfinfo_pages_text = detailed
        page_sizes = {int(m.group(1)): (float(m.group(2)), float(m.group(3)))
                      for m in re.finditer(r"^Page\s+(\d+)\s+size:\s*([0-9.]+)\s+x\s+([0-9.]+)\s+pts", detailed, re.M)}
        rotations = {int(m.group(1)): int(float(m.group(2))) for m in re.finditer(r"^Page\s+(\d+)\s+rot:\s*([-0-9.]+)", detailed, re.M)}
        crops = {}
        for m in re.finditer(r"^Page\s+(\d+)\s+CropBox:\s*([-0-9.]+)\s+([-0-9.]+)\s+([-0-9.]+)\s+([-0-9.]+)", detailed, re.M):
            crops[int(m.group(1))] = Rect(*[float(m.group(i)) for i in range(2, 6)])
        if len(page_sizes) != count:
            raise PDFError("pdfinfo did not report real dimensions for every page.")
        self.pages = [PDFPage(self, n, *page_sizes[n], rotation=rotations.get(n, 0), crop_box=crops.get(n))
                      for n in range(1, count + 1)]
        self.page_texts = []
        for number in range(1, count + 1):
            proc = run_process([text_exe, "-layout", "-enc", "UTF-8", "-f", number, "-l", number,
                                str(self.path), "-"], timeout=timeout)
            text = _decode(proc.stdout).replace("\x0c", "")
            self.page_texts.append(text)
        if not any(text.strip() for text in self.page_texts):
            raise PDFError("Source PDF has no extractable text; exact evidence cannot be validated.")

    def __len__(self):
        return len(self.pages)

    def __getitem__(self, index):
        return self.pages[index]

    def close(self):
        return None

    def fonts(self, first=1, last=None):
        exe = tool_path("pdffonts")
        if not exe:
            raise PDFError("pdffonts is required for rendered-font inventory but was not found.")
        last = last or len(self)
        proc = run_process([exe, "-f", first, "-l", last, str(self.path)], timeout=self.timeout)
        text = _decode(proc.stdout)
        rows = text.splitlines()
        return [line.split()[0] for line in rows[2:] if line.split()]


def open_pdf(path, **kwargs):
    return PDFDocument(path, **kwargs)
