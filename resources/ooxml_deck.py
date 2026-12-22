#!/usr/bin/env python3
"""Minimal, safety-oriented PowerPoint OOXML reader/editor using only stdlib.

The wrappers intentionally resemble the subset of python-pptx used by this Skill.
Original package bytes are retained until a specific part is dirtied.  In particular,
slide masters, layouts and themes are never normalized or saved as a side effect.
Placeholder geometry is resolved through the actual layout and then master chain.
"""
from __future__ import annotations

import copy
import hashlib
import os
import posixpath
import re
import tempfile
import zipfile
from collections import Counter
from pathlib import Path, PurePosixPath
from urllib.parse import unquote, urlsplit
import xml.etree.ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}
for prefix in ("a", "p", "r"):
    ET.register_namespace(prefix, NS[prefix])

RT_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
RT = {key: RT_BASE + key for key in ("slide", "slideLayout", "slideMaster", "notesSlide", "notesMaster", "image", "theme")}
CT = {
    "slide": "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
    "notesSlide": "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
    "notesMaster": "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml",
}


class OOXMLerror(ValueError):
    pass


def qn(name):
    prefix, local = name.split(":")
    return "{%s}%s" % (NS[prefix], local)


def local(tag):
    return tag.rsplit("}", 1)[-1]


def xml_bytes(root):
    # OPC consumers (including some LibreOffice builds) are more interoperable
    # with the conventional default Relationships/Content_Types namespace than
    # an arbitrary ns0 prefix, even though both are legal XML Namespaces.
    if root.tag == qn("pr:Relationships"):
        ET.register_namespace("", NS["pr"])
    elif root.tag == qn("ct:Types"):
        ET.register_namespace("", NS["ct"])
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + ET.tostring(root, encoding="utf-8", short_empty_elements=True)


def safe_part_name(name):
    name = str(name).replace("\\", "/").lstrip("/")
    pure = PurePosixPath(name)
    if not name or name.startswith("../") or ".." in pure.parts or pure.is_absolute():
        raise OOXMLerror("Unsafe package part name: %r" % name)
    return name


def resolve_target(source_part, target):
    split = urlsplit(str(target))
    if split.scheme or split.netloc:
        raise OOXMLerror("External relationship cannot be resolved as an internal part.")
    target = unquote(split.path).replace("\\", "/")
    if target.startswith("/"):
        resolved = posixpath.normpath(target.lstrip("/"))
    else:
        resolved = posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))
    return safe_part_name(resolved)


def relative_target(source_part, target_part):
    return posixpath.relpath(target_part, posixpath.dirname(source_part))


def part_ref_name(part):
    return "/" + part


class PartRef:
    def __init__(self, package, name):
        self.package = package
        self.name = name
        self.partname = part_ref_name(name)


class Relationships:
    def __init__(self, package, source_part):
        self.package = package
        self.source_part = source_part
        self.name = posixpath.join(posixpath.dirname(source_part), "_rels", posixpath.basename(source_part) + ".rels")
        if self.name in package.parts:
            self.root = package.xml(self.name)
        else:
            self.root = ET.Element(qn("pr:Relationships"))
            # Register newly created .rels immediately; a subsequent rels()
            # call must see the layout/notes/image relationships just added.
            package._xml[self.name] = self.root
            package.parts[self.name] = xml_bytes(self.root)
            package.dirty.add(self.name)

    def all(self):
        return list(self.root.findall(qn("pr:Relationship")))

    def get(self, rid):
        for item in self.all():
            if item.get("Id") == rid:
                return item
        return None

    def by_type(self, relationship_type):
        return [x for x in self.all() if x.get("Type") == relationship_type]

    def target(self, item):
        if item.get("TargetMode") == "External":
            raise OOXMLerror("External relationship is not a package part.")
        return resolve_target(self.source_part, item.get("Target", ""))

    def add(self, relationship_type, target_part, rid=None):
        used = {x.get("Id") for x in self.all()}
        if rid is None:
            number = 1
            while "rId%d" % number in used:
                number += 1
            rid = "rId%d" % number
        elif rid in used:
            raise OOXMLerror("Relationship ID already exists: " + rid)
        item = ET.SubElement(self.root, qn("pr:Relationship"), {"Id": rid, "Type": relationship_type,
                                                                "Target": relative_target(self.source_part, target_part)})
        self.package.dirty.add(self.name)
        return item

    def remove(self, rid):
        item = self.get(rid)
        if item is not None:
            self.root.remove(item)
            self.package.dirty.add(self.name)


class Package:
    def __init__(self, path):
        self.path = Path(path)
        self.parts, self.zipinfo, self._xml = {}, {}, {}
        self.dirty = set()
        try:
            with zipfile.ZipFile(self.path) as archive:
                duplicates = [name for name, count in Counter(archive.namelist()).items() if count > 1]
                if duplicates:
                    raise OOXMLerror("PPTX contains duplicate package part names: " + ", ".join(duplicates[:5]))
                for info in archive.infolist():
                    name = safe_part_name(info.filename)
                    if name != info.filename.rstrip("/") or info.is_dir():
                        if info.is_dir():
                            continue
                        raise OOXMLerror("Unsafe/noncanonical package part path: " + info.filename)
                    self.parts[name] = archive.read(info.filename)
                    self.zipinfo[name] = copy.copy(info)
        except (zipfile.BadZipFile, OSError) as exc:
            raise OOXMLerror("Damaged or unsupported PPTX/POTX: %s" % exc)
        for required in ("[Content_Types].xml", "ppt/presentation.xml", "ppt/_rels/presentation.xml.rels"):
            if required not in self.parts:
                raise OOXMLerror("Presentation package is missing " + required)

    def xml(self, name):
        if name not in self._xml:
            try:
                self._xml[name] = ET.fromstring(self.parts[name])
            except (KeyError, ET.ParseError) as exc:
                raise OOXMLerror("Cannot parse XML part %s: %s" % (name, exc))
        return self._xml[name]

    def rels(self, source_part):
        return Relationships(self, source_part)

    def iter_parts(self):
        return [PartRef(self, name) for name in sorted(self.parts)]

    def content_types(self):
        return self.xml("[Content_Types].xml")

    def ensure_override(self, part, content_type):
        root = self.content_types()
        for item in root.findall(qn("ct:Override")):
            if item.get("PartName", "").lstrip("/") == part:
                if item.get("ContentType") != content_type:
                    raise OOXMLerror("Conflicting content type for " + part)
                return
        ET.SubElement(root, qn("ct:Override"), {"PartName": "/" + part, "ContentType": content_type})
        self.dirty.add("[Content_Types].xml")

    def remove_override(self, part):
        root = self.content_types()
        for item in list(root.findall(qn("ct:Override"))):
            if item.get("PartName", "").lstrip("/") == part:
                root.remove(item)
                self.dirty.add("[Content_Types].xml")

    def ensure_default(self, extension, content_type):
        extension = extension.lower().lstrip(".")
        root = self.content_types()
        for item in root.findall(qn("ct:Default")):
            if item.get("Extension", "").lower() == extension:
                return
        item = ET.Element(qn("ct:Default"), {"Extension": extension, "ContentType": content_type})
        root.insert(0, item)
        self.dirty.add("[Content_Types].xml")

    def new_part(self, root, name, content_type):
        name = safe_part_name(name)
        if name in self.parts:
            raise OOXMLerror("Refusing to overwrite an existing package part: " + name)
        self._xml[name] = root
        self.parts[name] = xml_bytes(root)
        self.dirty.add(name)
        self.ensure_override(name, content_type)

    def remove_part(self, name):
        self.parts.pop(name, None)
        self._xml.pop(name, None)
        self.zipinfo.pop(name, None)
        self.dirty.discard(name)
        self.remove_override(name)

    def content_type_for(self, part):
        for item in self.content_types().findall(qn("ct:Override")):
            if item.get("PartName", "").lstrip("/") == part:
                return item.get("ContentType")
        extension = part.rsplit(".", 1)[-1].lower() if "." in part else ""
        for item in self.content_types().findall(qn("ct:Default")):
            if item.get("Extension", "").lower() == extension:
                return item.get("ContentType")
        raise OOXMLerror("No content type recorded for package part " + part)

    def copy_part_from(self, source, source_part):
        """Copy a binary/XML part with its content type, choosing a new path on conflict."""
        if source_part not in source.parts:
            raise OOXMLerror("Source package has no part " + source_part)
        data = source.parts[source_part]
        content_type = source.content_type_for(source_part)
        target = source_part
        if target in self.parts and self.parts[target] != data:
            directory = posixpath.dirname(source_part)
            filename = posixpath.basename(source_part)
            stem, extension = posixpath.splitext(filename)
            number = 2
            while True:
                candidate = posixpath.join(directory, "%s-copy%d%s" % (stem, number, extension))
                if candidate not in self.parts or self.parts[candidate] == data:
                    target = candidate
                    break
                number += 1
        if target not in self.parts:
            self.parts[target] = data
            self.zipinfo[target] = None
        self.ensure_override(target, content_type)
        return target

    def copy_part_tree_from(self, source, source_part):
        """Copy a chart part and every internal rel target (style/colors/workbook)."""
        mapping = {}
        relationships_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        def visit(name):
            if name in mapping:
                return mapping[name]
            target = self.copy_part_from(source, name)
            mapping[name] = target
            rel_name = posixpath.join(posixpath.dirname(name), "_rels", posixpath.basename(name) + ".rels")
            if rel_name not in source.parts:
                return target
            source_rels = source.rels(name)
            target_rels = self.rels(target)
            used = {item.get("Id") for item in target_rels.all()}
            for relation in source_rels.all():
                relation_type = relation.get("Type")
                relation_id = relation.get("Id")
                if relation.get("TargetMode") == "External":
                    while relation_id in used:
                        relation_id = "rId%d" % (max([int(x[3:]) for x in used if str(x).startswith("rId") and str(x)[3:].isdigit()] + [0]) + 1)
                    used.add(relation_id)
                    ET.SubElement(target_rels.root, qn("pr:Relationship"),
                                  {"Id": relation_id, "Type": relation_type,
                                   "Target": relation.get("Target", ""), "TargetMode": "External"})
                    self.dirty.add(target_rels.name)
                    continue
                dependency = source_rels.target(relation)
                target_dependency = visit(dependency)
                if relation_id in used:
                    target_rels.add(relation_type, target_dependency)
                else:
                    target_rels.add(relation_type, target_dependency, rid=relation_id)
                    used.add(relation_id)
            return target
        return visit(source_part), mapping

    def save(self, path):
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        for name in self.dirty:
            if name in self._xml and name in self.parts:
                self.parts[name] = xml_bytes(self._xml[name])
        fd, temp = tempfile.mkstemp(prefix=path.name + ".", dir=str(path.parent))
        os.close(fd)
        try:
            with zipfile.ZipFile(temp, "w") as target:
                for name in sorted(self.parts):
                    info = self.zipinfo.get(name)
                    if info is None:
                        info = zipfile.ZipInfo(name)
                        info.compress_type = zipfile.ZIP_DEFLATED
                        info.external_attr = 0o600 << 16
                    else:
                        info = copy.copy(info)
                    target.writestr(info, self.parts[name])
            os.replace(temp, path)
        finally:
            if os.path.exists(temp):
                os.unlink(temp)


class PlaceholderType(int):
    LABELS = {1: "TITLE", 2: "BODY", 3: "CENTER_TITLE", 4: "SUBTITLE", 5: "VERTICAL_TITLE",
              6: "VERTICAL_BODY", 7: "OBJECT", 8: "CHART", 9: "BITMAP", 10: "MEDIA_CLIP",
              11: "ORG_CHART", 12: "TABLE", 13: "SLIDE_NUMBER", 14: "HEADER", 15: "FOOTER",
              16: "DATE", 17: "VERTICAL_OBJECT", 18: "PICTURE", 101: "SLIDE_IMAGE", -2: "MIXED"}

    def __str__(self):
        return "%s (%d)" % (self.LABELS.get(int(self), "UNKNOWN"), int(self))


class PlaceholderFormat:
    def __init__(self, shape):
        self.shape = shape
        ph = shape.ph_element
        if ph is None:
            raise OOXMLerror("Shape is not a placeholder")
        self.idx = int(ph.get("idx", "0"))
        raw = ph.get("type", "obj")
        values = {"title": 1, "body": 2, "ctrTitle": 3, "subTitle": 4, "vertTitle": 5,
                  "vertBody": 6, "obj": 7, "chart": 8, "bitmap": 9, "clipArt": 10, "dgm": 11,
                  "tbl": 12, "sldNum": 13, "hdr": 14, "ftr": 15, "dt": 16, "vertObj": 17,
                  "pic": 18, "sldImg": 101}
        self.type = PlaceholderType(values.get(raw, -2))
        self.raw_type = raw


class PointSize:
    def __init__(self, pt):
        self.pt = float(pt)


class Font:
    def __init__(self, run):
        self.run = run

    @property
    def rpr(self):
        return self.run.element.find(qn("a:rPr"))

    @property
    def name(self):
        rpr = self.rpr
        latin = rpr.find(qn("a:latin")) if rpr is not None else None
        return latin.get("typeface") if latin is not None else None

    @name.setter
    def name(self, value):
        rpr = self.run.ensure_rpr()
        latin = rpr.find(qn("a:latin"))
        if latin is None:
            latin = ET.SubElement(rpr, qn("a:latin"))
        latin.set("typeface", str(value))

    @property
    def size(self):
        rpr = self.rpr
        try:
            return PointSize(int(rpr.get("sz")) / 100) if rpr is not None and rpr.get("sz") else None
        except ValueError:
            return None

    @size.setter
    def size(self, value):
        pt = value.pt if hasattr(value, "pt") else float(value) / 12700
        self.run.ensure_rpr().set("sz", str(int(round(float(pt) * 100))))

    @property
    def bold(self):
        rpr = self.rpr
        return _xml_bool(rpr.get("b")) if rpr is not None and rpr.get("b") is not None else None

    @bold.setter
    def bold(self, value):
        if value is None:
            self.run.ensure_rpr().attrib.pop("b", None)
        else:
            self.run.ensure_rpr().set("b", "1" if value else "0")

    @property
    def italic(self):
        rpr = self.rpr
        return _xml_bool(rpr.get("i")) if rpr is not None and rpr.get("i") is not None else None


def _xml_bool(value):
    return str(value).lower() in ("1", "true", "on")


class Run:
    def __init__(self, shape, element, part):
        self.shape, self.element, self.part = shape, element, part
        self.font = Font(self)

    @property
    def text(self):
        node = self.element.find(qn("a:t"))
        return node.text or "" if node is not None else ""

    @text.setter
    def text(self, value):
        node = self.element.find(qn("a:t"))
        if node is None:
            node = ET.SubElement(self.element, qn("a:t"))
        node.text = str(value)
        self.part.mark_text_dirty()

    def ensure_rpr(self):
        rpr = self.element.find(qn("a:rPr"))
        if rpr is None:
            rpr = ET.Element(qn("a:rPr"))
            self.element.insert(0, rpr)
        return rpr


class Paragraph:
    def __init__(self, shape, element):
        self.shape, self.element = shape, element

    @property
    def runs(self):
        return [Run(self.shape, item, self.shape.owner) for item in self.element
                if local(item.tag) == "r"]

    @property
    def level(self):
        ppr = self.element.find(qn("a:pPr"))
        try:
            return int(ppr.get("lvl", "0")) if ppr is not None else 0
        except ValueError:
            return 0

    @level.setter
    def level(self, value):
        ppr = self.element.find(qn("a:pPr"))
        if ppr is None:
            ppr = ET.Element(qn("a:pPr"))
            self.element.insert(0, ppr)
        ppr.set("lvl", str(int(value)))
        self.shape.owner.mark_text_dirty()

    @property
    def text(self):
        values = []
        for child in self.element:
            kind = local(child.tag)
            if kind in ("r", "fld"):
                t = child.find(qn("a:t"))
                values.append(t.text or "" if t is not None else "")
            elif kind == "br":
                values.append("\n")
        return "".join(values)

    @text.setter
    def text(self, value):
        template = next((copy.deepcopy(r.element) for r in self.runs), None)
        for child in list(self.element):
            if local(child.tag) in ("r", "fld", "br"):
                self.element.remove(child)
        run = template or ET.Element(qn("a:r"))
        for t in list(run.findall(qn("a:t"))):
            run.remove(t)
        text = ET.SubElement(run, qn("a:t"))
        text.text = str(value)
        end = self.element.find(qn("a:endParaRPr"))
        self.element.insert(list(self.element).index(end) if end is not None else len(self.element), run)
        self.shape.owner.mark_text_dirty()


class AutoSizeValue(int):
    def __str__(self):
        return {0: "NONE (0)", 1: "SHAPE_TO_FIT_TEXT (1)", 2: "TEXT_TO_FIT_SHAPE (2)"}.get(int(self), str(int(self)))


class TextFrame:
    def __init__(self, shape):
        self.shape = shape

    @property
    def element(self):
        return self.shape.element.find(qn("p:txBody"))

    @property
    def paragraphs(self):
        return [Paragraph(self.shape, item) for item in self.element.findall(qn("a:p"))]

    @property
    def text(self):
        return "\n".join(p.text for p in self.paragraphs)

    @text.setter
    def text(self, value):
        set_text_frame(self.shape, str(value).split("\n"), None, "body")

    def clear(self):
        tx = self.element
        template = next(iter(tx.findall(qn("a:p"))), None)
        for p in list(tx.findall(qn("a:p"))):
            tx.remove(p)
        p = copy.deepcopy(template) if template is not None else ET.Element(qn("a:p"))
        for child in list(p):
            if local(child.tag) in ("r", "fld", "br"):
                p.remove(child)
        tx.append(p)
        self.shape.owner.mark_text_dirty()

    def add_paragraph(self):
        p = ET.SubElement(self.element, qn("a:p"))
        self.shape.owner.mark_text_dirty()
        return Paragraph(self.shape, p)

    @property
    def word_wrap(self):
        body = self.element.find(qn("a:bodyPr"))
        if body is None or body.get("wrap") is None:
            return None
        return body.get("wrap") != "none"

    @word_wrap.setter
    def word_wrap(self, value):
        body = self.element.find(qn("a:bodyPr"))
        if body is not None:
            body.set("wrap", "square" if value else "none")
            self.shape.owner.mark_text_dirty()

    @property
    def auto_size(self):
        body = self.element.find(qn("a:bodyPr"))
        if body is None:
            return None
        if body.find(qn("a:noAutofit")) is not None:
            return AutoSizeValue(0)
        if body.find(qn("a:normAutofit")) is not None:
            return AutoSizeValue(2)
        if body.find(qn("a:spAutoFit")) is not None:
            return AutoSizeValue(1)
        return None

    @auto_size.setter
    def auto_size(self, value):
        body = self.element.find(qn("a:bodyPr"))
        if body is None:
            return
        for name in ("a:noAutofit", "a:normAutofit", "a:spAutoFit"):
            node = body.find(qn(name))
            if node is not None:
                body.remove(node)
        if str(value).upper() in ("NONE", "0", "MSO_AUTO_SIZE.NONE"):
            ET.SubElement(body, qn("a:noAutofit"))
        self.shape.owner.mark_text_dirty()


class ShapeType(int):
    """Int-compatible enum whose display matches python-pptx precondition hashes."""
    LABELS = {6: "GROUP (6)", 13: "PICTURE (13)", 14: "PLACEHOLDER (14)",
              17: "TEXT_BOX (17)", 19: "GRAPHIC_FRAME (19)"}

    def __str__(self):
        return self.LABELS.get(int(self), str(int(self)))


class Shape:
    def __init__(self, owner, element):
        self.owner, self.element, self._element = owner, element, element
        self.text_frame = TextFrame(self) if self.has_text_frame else None

    @property
    def tag_kind(self):
        return local(self.element.tag)

    @property
    def cnvpr(self):
        paths = {"sp": "p:nvSpPr/p:cNvPr", "pic": "p:nvPicPr/p:cNvPr", "grpSp": "p:nvGrpSpPr/p:cNvPr",
                 "graphicFrame": "p:nvGraphicFramePr/p:cNvPr", "cxnSp": "p:nvCxnSpPr/p:cNvPr"}
        path = paths.get(self.tag_kind)
        return self.element.find(path, NS) if path else None

    @property
    def shape_id(self):
        node = self.cnvpr
        try:
            return int(node.get("id"))
        except (TypeError, ValueError, AttributeError):
            raise OOXMLerror("Shape lacks a valid stable cNvPr id.")

    @property
    def name(self):
        return self.cnvpr.get("name", "") if self.cnvpr is not None else ""

    @name.setter
    def name(self, value):
        if self.cnvpr is None:
            raise OOXMLerror("Cannot name a shape without cNvPr")
        self.cnvpr.set("name", str(value))
        self.owner.mark_text_dirty()

    @property
    def shape_type(self):
        if self.tag_kind == "pic":
            return ShapeType(13)
        if self.tag_kind == "grpSp":
            return ShapeType(6)
        if self.tag_kind == "graphicFrame":
            return ShapeType(19)
        return ShapeType(14 if self.is_placeholder else 17)

    @property
    def ph_element(self):
        paths = {"sp": "p:nvSpPr/p:nvPr/p:ph", "pic": "p:nvPicPr/p:nvPr/p:ph", "grpSp": "p:nvGrpSpPr/p:nvPr/p:ph",
                 "graphicFrame": "p:nvGraphicFramePr/p:nvPr/p:ph", "cxnSp": "p:nvCxnSpPr/p:nvPr/p:ph"}
        path = paths.get(self.tag_kind)
        return self.element.find(path, NS) if path else None

    @property
    def is_placeholder(self):
        return self.ph_element is not None

    @property
    def placeholder_format(self):
        return PlaceholderFormat(self)

    @property
    def has_text_frame(self):
        return self.tag_kind == "sp" and self.element.find(qn("p:txBody")) is not None

    @property
    def text(self):
        return self.text_frame.text if self.has_text_frame else ""

    @text.setter
    def text(self, value):
        if not self.has_text_frame:
            raise OOXMLerror("Shape has no editable text body")
        self.text_frame.text = value

    def direct_xfrm(self):
        paths = {"sp": "p:spPr/a:xfrm", "pic": "p:spPr/a:xfrm", "grpSp": "p:grpSpPr/a:xfrm", "graphicFrame": "p:xfrm"}
        path = paths.get(self.tag_kind)
        return self.element.find(path, NS) if path else None

    def inherited_placeholder(self):
        if not self.is_placeholder:
            return None
        return self.owner.inherited_placeholder(self)

    def resolved_xfrm(self):
        direct = self.direct_xfrm()
        if direct is not None:
            return direct
        inherited = self.inherited_placeholder()
        return inherited.resolved_xfrm() if inherited is not None and inherited is not self else None

    @property
    def bbox_emu(self):
        xfrm = self.resolved_xfrm()
        if xfrm is None:
            return [0, 0, 0, 0]
        off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
        if off is None or ext is None:
            return [0, 0, 0, 0]
        try:
            return [int(off.get("x", "0")), int(off.get("y", "0")), int(ext.get("cx", "0")), int(ext.get("cy", "0"))]
        except ValueError:
            return [0, 0, 0, 0]

    def _set_coordinate(self, key, value):
        original_bbox = self.bbox_emu
        xfrm = self.direct_xfrm()
        if xfrm is None:
            if self.tag_kind not in ("sp", "pic"):
                raise OOXMLerror("Geometry override is supported only for sp/pic shapes.")
            # Materialize a local override from the actual inherited layout/master
            # transform.  Preserve rotation/flips/extension data as well as all four
            # resolved bbox values; a geometry edit must not reset other xfrm state.
            inherited_xfrm = self.resolved_xfrm()
            sppr = self.element.find(qn("p:spPr"))
            if sppr is None:
                sppr = ET.Element(qn("p:spPr"))
                # Place spPr before txBody when possible.
                tx = self.element.find(qn("p:txBody"))
                self.element.insert(list(self.element).index(tx) if tx is not None else len(self.element), sppr)
            xfrm = copy.deepcopy(inherited_xfrm) if inherited_xfrm is not None else ET.Element(qn("a:xfrm"))
            sppr.insert(0, xfrm)
        off = xfrm.find(qn("a:off"))
        ext = xfrm.find(qn("a:ext"))
        if off is None:
            off = ET.Element(qn("a:off"), {"x": str(original_bbox[0]), "y": str(original_bbox[1])})
            xfrm.insert(0, off)
        if ext is None:
            ext = ET.Element(qn("a:ext"), {"cx": str(original_bbox[2]), "cy": str(original_bbox[3])})
            xfrm.insert(list(xfrm).index(off) + 1, ext)
        node = off if key in ("x", "y") else ext
        node.set(key, str(int(value)))
        self.owner.mark_text_dirty()

    left = property(lambda s: s.bbox_emu[0], lambda s, v: s._set_coordinate("x", v))
    top = property(lambda s: s.bbox_emu[1], lambda s, v: s._set_coordinate("y", v))
    width = property(lambda s: s.bbox_emu[2], lambda s, v: s._set_coordinate("cx", v))
    height = property(lambda s: s.bbox_emu[3], lambda s, v: s._set_coordinate("cy", v))

    @property
    def rotation(self):
        xfrm = self.resolved_xfrm()
        try:
            return float(xfrm.get("rot", "0")) / 60000 if xfrm is not None else 0.0
        except ValueError:
            return 0.0

    @property
    def image(self):
        if self.tag_kind != "pic":
            raise OOXMLerror("Not a picture")
        blip = self.element.find("p:blipFill/a:blip", NS)
        rid = blip.get(qn("r:embed")) if blip is not None else None
        if not rid:
            raise OOXMLerror("Picture has no embedded image relationship")
        rel = self.owner.package.rels(self.owner.partname).get(rid)
        if rel is None:
            raise OOXMLerror("Picture relationship is missing: " + rid)
        target = self.owner.package.rels(self.owner.partname).target(rel)
        blob = self.owner.package.parts[target]
        return ImageRef(blob, target.rsplit(".", 1)[-1].lower())


class ImageRef:
    def __init__(self, blob, ext):
        self.blob, self.ext = blob, ext


class ShapeCollection:
    def __init__(self, owner):
        self.owner = owner

    def __iter__(self):
        tree = self.owner.sp_tree
        if tree is None:
            return iter(())
        kinds = {"sp", "pic", "grpSp", "graphicFrame", "cxnSp"}
        return iter([Shape(self.owner, item) for item in list(tree) if local(item.tag) in kinds])

    def __len__(self):
        return sum(1 for _ in self)

    def __getitem__(self, index):
        return list(self)[index]

    @staticmethod
    def _image_kind(data, suffix=""):
        """Identify real image bytes without changing them (stdlib only)."""
        suffix = str(suffix).lower().lstrip(".")
        if data.startswith(b"\x89PNG\r\n\x1a\n"):
            return "png", "image/png"
        if data.startswith(b"\xff\xd8\xff"):
            return "jpeg", "image/jpeg"
        if data.startswith((b"GIF87a", b"GIF89a")):
            return "gif", "image/gif"
        if data.startswith(b"BM"):
            return "bmp", "image/bmp"
        if data.startswith((b"II*\x00", b"MM\x00*")):
            return "tiff", "image/tiff"
        if b"<svg" in data[:2048].lower():
            return "svg", "image/svg+xml"
        if len(data) >= 44 and data[:4] == b"\x01\x00\x00\x00" and data[40:44] == b" EMF":
            return "emf", "image/x-emf"
        if data[:8] in (b"\xd7\xcd\xc6\x9a", b"\x01\x00\x09\x00"):
            return "wmf", "image/x-wmf"
        if suffix in {"png", "jpg", "jpeg", "gif", "bmp", "tif", "tiff", "svg", "emf", "wmf"}:
            canonical = "jpeg" if suffix == "jpg" else "tiff" if suffix == "tif" else suffix
            content = {"png": "image/png", "jpeg": "image/jpeg", "gif": "image/gif", "bmp": "image/bmp",
                       "tiff": "image/tiff", "svg": "image/svg+xml", "emf": "image/x-emf", "wmf": "image/x-wmf"}[canonical]
            return canonical, content
        raise OOXMLerror("Unsupported or unreadable picture bytes.")

    @staticmethod
    def image_dimensions(data, kind):
        """Best-effort stdlib pixel dimensions for common raster headers."""
        try:
            if kind == "png" and len(data) >= 24:
                return int.from_bytes(data[16:20], "big"), int.from_bytes(data[20:24], "big")
            if kind == "gif" and len(data) >= 10:
                return int.from_bytes(data[6:8], "little"), int.from_bytes(data[8:10], "little")
            if kind == "bmp" and len(data) >= 26:
                header = int.from_bytes(data[14:18], "little")
                if header == 12 and len(data) >= 22:
                    return int.from_bytes(data[18:20], "little"), int.from_bytes(data[20:22], "little")
                return abs(int.from_bytes(data[18:22], "little", signed=True)), abs(int.from_bytes(data[22:26], "little", signed=True))
            if kind == "jpeg":
                pos = 2
                while pos + 9 <= len(data):
                    if data[pos] != 0xFF:
                        pos += 1
                        continue
                    while pos < len(data) and data[pos] == 0xFF:
                        pos += 1
                    if pos >= len(data):
                        break
                    marker = data[pos]
                    pos += 1
                    if marker in (0xD8, 0xD9) or 0xD0 <= marker <= 0xD7:
                        continue
                    if pos + 2 > len(data):
                        break
                    length = int.from_bytes(data[pos:pos + 2], "big")
                    if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                        if pos + 7 <= len(data):
                            return int.from_bytes(data[pos + 5:pos + 7], "big"), int.from_bytes(data[pos + 3:pos + 5], "big")
                    if length < 2:
                        break
                    pos += length
            if kind == "tiff" and len(data) >= 8:
                endian = "little" if data[:2] == b"II" else "big"
                offset = int.from_bytes(data[4:8], endian)
                if 8 <= offset <= len(data) - 2:
                    count = int.from_bytes(data[offset:offset + 2], endian)
                    width = height = None
                    for i in range(min(count, 512)):
                        entry = offset + 2 + 12 * i
                        if entry + 12 > len(data):
                            break
                        tag = int.from_bytes(data[entry:entry + 2], endian)
                        typ = int.from_bytes(data[entry + 2:entry + 4], endian)
                        val = int.from_bytes(data[entry + 8:entry + 12], endian)
                        if tag == 256:
                            width = val
                        elif tag == 257:
                            height = val
                        if width and height:
                            return width, height
            if kind == "emf" and len(data) >= 32:
                # EMF rclBounds is inclusive device pixels at bytes 8..24.
                left = int.from_bytes(data[8:12], "little", signed=True)
                top = int.from_bytes(data[12:16], "little", signed=True)
                right = int.from_bytes(data[16:20], "little", signed=True)
                bottom = int.from_bytes(data[20:24], "little", signed=True)
                if right > left and bottom > top:
                    return right - left + 1, bottom - top + 1
        except Exception:
            pass
        return None

    def _add_picture_bytes(self, data, kind, content_type, left, top, width, height, name=None, source_ext=""):
        package = self.owner.package
        number = 1
        while "ppt/media/image%d.%s" % (number, kind) in package.parts:
            number += 1
        target = "ppt/media/image%d.%s" % (number, kind)
        package.parts[target] = data
        package.ensure_default(kind, content_type)
        rels = package.rels(self.owner.partname)
        rel = rels.add(RT["image"], target)
        ids = [shape.shape_id for shape in self]
        shape_id = max(ids + [1]) + 1
        default_name = "Picture %d" % shape_id
        pic = ET.fromstring("""<p:pic xmlns:p="%s" xmlns:a="%s" xmlns:r="%s">
<p:nvPicPr><p:cNvPr id="%d" name="%s"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>""" %
                            (NS["p"], NS["a"], NS["r"], shape_id,
                             str(name if name else default_name).replace("&", "&amp;").replace("<", "&lt;").replace('"', "&quot;"),
                             rel.get("Id"), int(left), int(top), int(width), int(height)))
        self.owner.sp_tree.append(pic)
        package.dirty.add(self.owner.partname)
        return Shape(self.owner, pic)

    def add_picture(self, image_path, left, top, width=None, height=None, name=None):
        path = Path(image_path)
        data = path.read_bytes()
        kind, content_type = self._image_kind(data, path.suffix)
        dimensions = self.image_dimensions(data, kind)
        if width is None or height is None:
            if dimensions is None:
                raise OOXMLerror("Picture dimensions are not decodable from headers; supply explicit width/height from a verified source.")
            natural_w, natural_h = dimensions
            if width is None and height is None:
                width = int(natural_w / 300.0 * 914400)
                height = int(natural_h / 300.0 * 914400)
            elif width is None:
                width = int(int(height) * natural_w / float(natural_h))
            else:
                height = int(int(width) * natural_h / float(natural_w))
        return self._add_picture_bytes(data, kind, content_type, left, top, width, height,
                                       name=name, source_ext=path.suffix)

    def add_chart(self, source_deck, source_slide_index, source_shape_id, left, top, width, height, name=None):
        """Import a real native chart graphicFrame and its chart/workbook parts, preserving editability."""
        source = open_presentation(source_deck)
        source_slides = list(source.slides)
        if not (1 <= int(source_slide_index) <= len(source_slides)):
            raise OOXMLerror("Chart source slide index is outside the actual source deck.")
        source_slide = source_slides[int(source_slide_index) - 1]
        source_shape = next((item for item in source_slide.shapes if int(item.shape_id) == int(source_shape_id)), None)
        if source_shape is None:
            raise OOXMLerror("Chart source shape id was not found on the source slide.")
        chart_ns = "{http://schemas.openxmlformats.org/drawingml/2006/chart}chart"
        chart_node = source_shape.element.find(".//" + chart_ns)
        if chart_node is None:
            raise OOXMLerror("Source shape is not a native DrawingML chart graphicFrame.")
        chart_rid = chart_node.get(qn("r:id"))
        source_rels = source.package.rels(source_slide.partname)
        relation = source_rels.get(chart_rid)
        if relation is None:
            raise OOXMLerror("Source chart relationship is missing.")
        source_chart_part = source_rels.target(relation)
        target_chart_part, mapping = self.owner.package.copy_part_tree_from(source.package, source_chart_part)
        target_rels = self.owner.package.rels(self.owner.partname)
        chart_relationship_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
        new_relation = target_rels.add(chart_relationship_type, target_chart_part)
        element = copy.deepcopy(source_shape.element)
        new_chart_node = element.find(".//" + chart_ns)
        new_chart_node.set(qn("r:id"), new_relation.get("Id"))
        ids = [shape.shape_id for shape in self]
        shape_id = max(ids + [1]) + 1
        c_nv_pr = element.find("p:nvGraphicFramePr/p:cNvPr", NS)
        if c_nv_pr is not None:
            c_nv_pr.set("id", str(shape_id))
            c_nv_pr.set("name", str(name or ("Imported chart %d" % shape_id)))
        nv_pr = element.find("p:nvGraphicFramePr/p:nvPr", NS)
        placeholder = nv_pr.find("p:ph", NS) if nv_pr is not None else None
        if placeholder is not None:
            nv_pr.remove(placeholder)
        # Contain-fit the native chart to the requested box without changing its aspect ratio.
        source_bbox = list(source_shape.bbox_emu)
        source_w, source_h = max(1, int(source_bbox[2])), max(1, int(source_bbox[3]))
        target_w, target_h = int(width), int(height)
        if target_w <= 0 or target_h <= 0:
            raise OOXMLerror("Chart target box must have positive width and height.")
        scale = min(target_w / float(source_w), target_h / float(source_h))
        new_w, new_h = int(round(source_w * scale)), int(round(source_h * scale))
        new_left = int(round(int(left) + (target_w - new_w) / 2.0))
        new_top = int(round(int(top) + (target_h - new_h) / 2.0))
        xfrm = element.find("p:xfrm", NS)
        if xfrm is None:
            xfrm = ET.Element(qn("p:xfrm"))
            element.insert(1, xfrm)
        for child in list(xfrm):
            xfrm.remove(child)
        ET.SubElement(xfrm, qn("a:off"), {"x": str(new_left), "y": str(new_top)})
        ET.SubElement(xfrm, qn("a:ext"), {"cx": str(new_w), "cy": str(new_h)})
        self.owner.sp_tree.append(element)
        self.owner.package.dirty.add(self.owner.partname)
        return Shape(self.owner, element), {
            "source_chart_part": source_chart_part, "target_chart_part": target_chart_part,
            "copied_parts": sorted(mapping.values()), "source_shape_id": int(source_shape_id),
            "source_slide_index": int(source_slide_index), "display_bbox_emu": [new_left, new_top, new_w, new_h],
            "source_bbox_emu": source_bbox, "aspect_ratio_preserved": True,
        }

    def add_textbox(self, left, top, width, height, name="Editable text box", text=""):
        """Create a real editable OOXML text box (fallback when a layout lacks a placeholder)."""
        ids = [shape.shape_id for shape in self]
        shape_id = max(ids + [1]) + 1
        safe_name = str(name).replace("&", "&amp;").replace("<", "&lt;").replace('"', "&quot;")
        if int(width) <= 0 or int(height) <= 0:
            raise OOXMLerror("Text box needs positive width and height.")
        sp = ET.fromstring("""<p:sp xmlns:p="%s" xmlns:a="%s">
<p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
<p:txBody><a:bodyPr wrap="square"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:t>%s</a:t></a:r></a:p></p:txBody></p:sp>""" %
                            (NS["p"], NS["a"], shape_id, safe_name, int(left), int(top), int(width), int(height),
                             str(text).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")))
        self.owner.sp_tree.append(sp)
        self.owner.package.dirty.add(self.owner.partname)
        return Shape(self.owner, sp)


class PartOwner:
    def __init__(self, presentation, partname):
        self.presentation, self.package, self.partname = presentation, presentation.package, partname
        self.part = PartRef(self.package, partname)

    @property
    def element(self):
        return self.package.xml(self.partname)

    @property
    def sp_tree(self):
        return self.element.find("p:cSld/p:spTree", NS)

    @property
    def shapes(self):
        return ShapeCollection(self)

    @property
    def placeholders(self):
        return [shape for shape in self.shapes if shape.is_placeholder]

    def mark_text_dirty(self):
        self.package.dirty.add(self.partname)

    def inherited_placeholder(self, shape):
        return None


class Master(PartOwner):
    def __init__(self, presentation, partname, index):
        super().__init__(presentation, partname)
        self.index = index
        self._layouts = None

    @property
    def slide_layouts(self):
        if self._layouts is None:
            rels = self.package.rels(self.partname)
            layouts = []
            for reference in self.element.findall("p:sldLayoutIdLst/p:sldLayoutId", NS):
                rel = rels.get(reference.get(qn("r:id")))
                if rel is None:
                    raise OOXMLerror("Slide master has a missing layout relationship.")
                target = rels.target(rel)
                layouts.append(self.presentation.layout(target, self))
            self._layouts = layouts
        return self._layouts


class Layout(PartOwner):
    def __init__(self, presentation, partname, master):
        super().__init__(presentation, partname)
        self.master = master

    @property
    def name(self):
        csld = self.element.find(qn("p:cSld"))
        return csld.get("name", "") if csld is not None else ""

    def inherited_placeholder(self, shape):
        return matching_placeholder(self.master, shape)


class NotesSlide(PartOwner):
    @property
    def notes_text_frame(self):
        for shape in self.placeholders:
            if "BODY" in str(shape.placeholder_format.type):
                if shape.has_text_frame:
                    return shape.text_frame
        # Repair a notes part that has no editable body rather than writing into
        # the slide-number or slide-image placeholder.
        tree = self.sp_tree
        ids = [s.shape_id for s in self.shapes]
        shape_id = max(ids + [1]) + 1
        sp = ET.fromstring("""<p:sp xmlns:p="%s" xmlns:a="%s"><p:nvSpPr><p:cNvPr id="%d" name="Notes Placeholder %d"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4343400"/><a:ext cx="5486400" cy="4114800"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t/></a:r></a:p></p:txBody></p:sp>""" % (NS["p"], NS["a"], shape_id, shape_id))
        tree.append(sp)
        self.mark_text_dirty()
        return Shape(self, sp).text_frame


class Slide(PartOwner):
    def __init__(self, presentation, partname, slide_id, rid):
        super().__init__(presentation, partname)
        self.slide_id, self.rid = slide_id, rid

    @property
    def slide_layout(self):
        rels = self.package.rels(self.partname)
        found = rels.by_type(RT["slideLayout"])
        if len(found) != 1:
            raise OOXMLerror("Slide %s does not have exactly one real slideLayout relationship." % self.partname)
        return self.presentation.layout(rels.target(found[0]))

    def inherited_placeholder(self, shape):
        layout = PresentationLayoutProxy(self.presentation, self.slide_layout)
        return matching_placeholder(layout, shape)

    @property
    def has_notes_slide(self):
        return bool(self.package.rels(self.partname).by_type(RT["notesSlide"]))

    @property
    def notes_slide(self):
        rels = self.package.rels(self.partname)
        found = rels.by_type(RT["notesSlide"])
        if found:
            target = rels.target(found[0])
            return self.presentation.notes(target)
        return self.presentation.create_notes_slide(self)


class PresentationLayoutProxy:
    """Avoid reconstructing a different master/layout chain during inheritance."""
    def __init__(self, presentation, layout):
        self.presentation, self.layout = presentation, layout

    def __getattr__(self, name):
        return getattr(self.layout, name)


def matching_placeholder(container, shape):
    candidates = list(container.placeholders)
    source = shape.placeholder_format
    exact = [p for p in candidates if p.placeholder_format.idx == source.idx and p.placeholder_format.raw_type == source.raw_type]
    if not exact:
        exact = [p for p in candidates if p.placeholder_format.idx == source.idx and source.idx != 0]
    if not exact and source.raw_type in ("title", "ctrTitle"):
        exact = [p for p in candidates if p.placeholder_format.raw_type in ("title", "ctrTitle")]
    if not exact and source.raw_type == "body":
        exact = [p for p in candidates if p.placeholder_format.raw_type in ("body", "obj")]
    if not exact:
        # PowerPoint layouts often renumber latent date/footer/slide-number
        # idx values relative to their real master.  A unique same-type master
        # placeholder is the valid inheritance relation in that case.
        exact = [p for p in candidates if p.placeholder_format.raw_type == source.raw_type]
    if len(exact) > 1:
        # Disambiguation is deterministic and does not pick unrelated decoration.
        exact = [p for p in exact if p.name == shape.name] or exact[:1]
    return exact[0] if exact else None


class SlideCollection:
    def __init__(self, presentation):
        self.presentation = presentation

    def list(self):
        return self.presentation._slides()

    def __iter__(self):
        return iter(self.list())

    def __len__(self):
        return len(self.list())

    def __getitem__(self, index):
        return self.list()[index]


class Presentation:
    def __init__(self, path):
        self.package = Package(path)
        self.path = Path(path)
        self.partname = "ppt/presentation.xml"
        self.part = PartRef(self.package, self.partname)
        self.root = self.package.xml(self.partname)
        self.rels = self.package.rels(self.partname)
        size = self.root.find(qn("p:sldSz"))
        if size is None:
            raise OOXMLerror("Presentation has no slide size.")
        try:
            self.slide_width, self.slide_height = int(size.get("cx")), int(size.get("cy"))
        except (TypeError, ValueError):
            raise OOXMLerror("Invalid presentation slide dimensions.")
        if min(self.slide_width, self.slide_height) <= 0:
            raise OOXMLerror("Presentation slide dimensions are zero.")
        self._layout_cache, self._master_cache, self._slide_cache, self._notes_cache = {}, {}, {}, {}
        self._retired_slide_ids = set()
        self.slide_masters = []
        for index, item in enumerate(self.root.findall("p:sldMasterIdLst/p:sldMasterId", NS)):
            rel = self.rels.get(item.get(qn("r:id")))
            if rel is None:
                raise OOXMLerror("Presentation master relationship is missing.")
            self.slide_masters.append(self.master(self.rels.target(rel), index))
        if not self.slide_masters:
            raise OOXMLerror("Presentation has no slide master.")
        self.slides = SlideCollection(self)
        # Parse all referenced slide XML and relationships early so damaged
        # inputs fail before any transaction/output can be committed.
        for slide in self.slides:
            _ = slide.element
            _ = slide.slide_layout

    def master(self, name, index=0):
        if name not in self._master_cache:
            self._master_cache[name] = Master(self, name, index)
        return self._master_cache[name]

    def layout(self, name, master=None):
        if name not in self._layout_cache:
            if master is None:
                master = next((m for m in self.slide_masters if any(l.partname == name for l in m.slide_layouts)), None)
            if master is None:
                raise OOXMLerror("Cannot resolve real master for layout " + name)
            self._layout_cache[name] = Layout(self, name, master)
        return self._layout_cache[name]

    def notes(self, name):
        if name not in self._notes_cache:
            self._notes_cache[name] = NotesSlide(self, name)
        return self._notes_cache[name]

    def _slides(self):
        output = []
        for item in self.root.findall("p:sldIdLst/p:sldId", NS):
            rid = item.get(qn("r:id"))
            rel = self.rels.get(rid)
            if rel is None:
                raise OOXMLerror("Slide ID references a missing presentation relationship.")
            name = self.rels.target(rel)
            try:
                slide_id = int(item.get("id"))
            except (TypeError, ValueError):
                raise OOXMLerror("Invalid p:sldId stable id.")
            if slide_id not in self._slide_cache or self._slide_cache[slide_id].partname != name:
                self._slide_cache[slide_id] = Slide(self, name, slide_id, rid)
            output.append(self._slide_cache[slide_id])
        return output

    def all_layouts(self):
        return [layout for master in self.slide_masters for layout in master.slide_layouts]

    def _new_slide_id(self):
        used = {s.slide_id for s in self.slides} | self._retired_slide_ids
        value = max(used | {255}) + 1
        if value > 2147483647:
            raise OOXMLerror("No valid stable slide ID remains.")
        return value

    def add_slide(self, layout):
        if layout.partname not in {x.partname for x in self.all_layouts()}:
            raise OOXMLerror("add_slide requires a layout belonging to this actual presentation.")
        number = 1
        while "ppt/slides/slide%d.xml" % number in self.package.parts:
            number += 1
        partname = "ppt/slides/slide%d.xml" % number
        root = ET.fromstring("""<p:sld xmlns:p="%s" xmlns:a="%s" xmlns:r="%s"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>""" % (NS["p"], NS["a"], NS["r"]))
        tree = root.find("p:cSld/p:spTree", NS)
        for placeholder in layout.placeholders:
            cloned = copy.deepcopy(placeholder.element)
            # Layout prompt strings are not slide content.  Preserve txBody,
            # paragraph/run formatting and inherited geometry but remove text.
            for text in cloned.iter(qn("a:t")):
                text.text = ""
            tree.append(cloned)
        self.package.new_part(root, partname, CT["slide"])
        self.package.rels(partname).add(RT["slideLayout"], layout.partname)
        rel = self.rels.add(RT["slide"], partname)
        slide_id = self._new_slide_id()
        list_node = self.root.find(qn("p:sldIdLst"))
        if list_node is None:
            list_node = ET.Element(qn("p:sldIdLst"))
            masters = self.root.find(qn("p:sldMasterIdLst"))
            self.root.insert(list(self.root).index(masters) + 1 if masters is not None else 0, list_node)
        item = ET.SubElement(list_node, qn("p:sldId"), {"id": str(slide_id), qn("r:id"): rel.get("Id")})
        self.package.dirty.add(self.partname)
        slide = Slide(self, partname, slide_id, rel.get("Id"))
        self._slide_cache[slide_id] = slide
        return slide

    def move_slide(self, old_index, new_index):
        slides = list(self.slides)
        if not (1 <= old_index <= len(slides) and 1 <= new_index <= len(slides)):
            raise OOXMLerror("Slide move index is outside actual slide order.")
        list_node = self.root.find(qn("p:sldIdLst"))
        children = list(list_node)
        item = children[old_index - 1]
        list_node.remove(item)
        list_node.insert(new_index - 1, item)
        self.package.dirty.add(self.partname)

    def delete_slide(self, index):
        slides = list(self.slides)
        if not 1 <= index <= len(slides):
            raise OOXMLerror("Slide delete index is outside actual slide order.")
        slide = slides[index - 1]
        list_node = self.root.find(qn("p:sldIdLst"))
        item = next(x for x in list_node if x.get(qn("r:id")) == slide.rid)
        self._retired_slide_ids.add(slide.slide_id)
        list_node.remove(item)
        self.rels.remove(slide.rid)
        self.package.dirty.add(self.partname)
        slide_rels = self.package.rels(slide.partname)
        for notes_rel in slide_rels.by_type(RT["notesSlide"]):
            notes_part = slide_rels.target(notes_rel)
            notes_rels_name = slide_rels.name.replace(posixpath.basename(slide.partname) + ".rels", posixpath.basename(notes_part) + ".rels")
            # Compute the notes rels name from its actual directory, not string guesses.
            notes_rels_name = posixpath.join(posixpath.dirname(notes_part), "_rels", posixpath.basename(notes_part) + ".rels")
            self.package.remove_part(notes_part)
            self.package.remove_part(notes_rels_name)
        self.package.remove_part(slide.partname)
        self.package.remove_part(slide_rels.name)
        self._slide_cache.pop(slide.slide_id, None)

    def _notes_master(self):
        for rel in self.rels.by_type(RT["notesMaster"]):
            return self.rels.target(rel)
        number = 1
        while "ppt/notesMasters/notesMaster%d.xml" % number in self.package.parts:
            number += 1
        name = "ppt/notesMasters/notesMaster%d.xml" % number
        root = ET.fromstring("""<p:notesMaster xmlns:p="%s" xmlns:a="%s" xmlns:r="%s"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:notesStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:notesStyle></p:notesMaster>""" % (NS["p"], NS["a"], NS["r"]))
        self.package.new_part(root, name, CT["notesMaster"])
        themes = [part for part in self.package.parts if re.fullmatch(r"ppt/theme/theme\d+\.xml", part)]
        if not themes:
            raise OOXMLerror("Cannot create notesMaster without an existing real theme.")
        self.package.rels(name).add(RT["theme"], sorted(themes)[0])
        rel = self.rels.add(RT["notesMaster"], name)
        list_node = self.root.find(qn("p:notesMasterIdLst"))
        if list_node is None:
            list_node = ET.Element(qn("p:notesMasterIdLst"))
            slide_list = self.root.find(qn("p:sldIdLst"))
            self.root.insert(list(self.root).index(slide_list) if slide_list is not None else len(self.root), list_node)
        ET.SubElement(list_node, qn("p:notesMasterId"), {qn("r:id"): rel.get("Id")})
        self.package.dirty.add(self.partname)
        return name

    def create_notes_slide(self, slide):
        master = self._notes_master()
        number = 1
        while "ppt/notesSlides/notesSlide%d.xml" % number in self.package.parts:
            number += 1
        name = "ppt/notesSlides/notesSlide%d.xml" % number
        root = ET.fromstring("""<p:notes xmlns:p="%s" xmlns:a="%s" xmlns:r="%s"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4343400"/><a:ext cx="5486400" cy="4114800"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t/></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>""" % (NS["p"], NS["a"], NS["r"]))
        self.package.new_part(root, name, CT["notesSlide"])
        rels = self.package.rels(name)
        rels.add(RT["notesMaster"], master)
        rels.add(RT["slide"], slide.partname)
        self.package.rels(slide.partname).add(RT["notesSlide"], name)
        return self.notes(name)

    def save(self, path):
        self.package.save(path)


def set_text_frame(shape, values, size_pt=None, role="body", font_family=None, cjk_font_family=None):
    """Edit only this txBody while retaining its template/run/paragraph styling.

    New runs clone the target's first real run properties (then endParaRPr).  No
    typeface or RGB color is invented: ``None`` means inherit/preserve the actual
    template value.  Only an explicitly requested family writes target-local
    a:latin (and optionally a:ea).  Font size is optional and auto shrink is
    explicitly disabled in this shape only.
    """
    if not isinstance(shape, Shape) or not shape.has_text_frame:
        raise OOXMLerror("Target is not an OOXML editable text shape.")
    tx = shape.element.find(qn("p:txBody"))
    old_paragraphs = list(tx.findall(qn("a:p")))
    template_p = old_paragraphs[0] if old_paragraphs else ET.Element(qn("a:p"))
    template_rpr = None
    for p in old_paragraphs:
        for child in p:
            if local(child.tag) in ("r", "fld"):
                rpr = child.find(qn("a:rPr"))
                if rpr is not None:
                    template_rpr = copy.deepcopy(rpr)
                    break
                end = p.find(qn("a:endParaRPr"))
                if end is not None:
                    template_rpr = copy.deepcopy(end)
                    template_rpr.tag = qn("a:rPr")
                    break
        if template_rpr is not None:
            break
    body = tx.find(qn("a:bodyPr"))
    if body is None:
        body = ET.Element(qn("a:bodyPr"))
        tx.insert(0, body)
    for auto in ("a:normAutofit", "a:spAutoFit", "a:noAutofit"):
        node = body.find(qn(auto))
        if node is not None:
            body.remove(node)
    ET.SubElement(body, qn("a:noAutofit"))
    for p in old_paragraphs:
        tx.remove(p)
    for value in values:
        p = copy.deepcopy(template_p)
        for child in list(p):
            if local(child.tag) in ("r", "fld", "br"):
                p.remove(child)
        rpr = copy.deepcopy(template_rpr) if template_rpr is not None else ET.Element(qn("a:rPr"))
        if size_pt is not None:
            rpr.set("sz", str(int(round(float(size_pt) * 100))))
        # A null family is an explicit inheritance/preservation instruction, not
        # permission to normalize the template to a preferred font.  Only the
        # edited target's new run receives these real DrawingML typeface nodes.
        if font_family is not None:
            latin = rpr.find(qn("a:latin"))
            if latin is None:
                latin = ET.SubElement(rpr, qn("a:latin"))
            latin.set("typeface", str(font_family))
        if cjk_font_family is not None:
            east_asian = rpr.find(qn("a:ea"))
            if east_asian is None:
                east_asian = ET.SubElement(rpr, qn("a:ea"))
            east_asian.set("typeface", str(cjk_font_family))
        run = ET.Element(qn("a:r"))
        run.append(rpr)
        text = ET.SubElement(run, qn("a:t"))
        text.text = str(value)
        if str(value).strip() != str(value):
            text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        end = p.find(qn("a:endParaRPr"))
        p.insert(list(p).index(end) if end is not None else len(p), run)
        tx.append(p)
    shape.owner.mark_text_dirty()


def open_presentation(path):
    return Presentation(path)
