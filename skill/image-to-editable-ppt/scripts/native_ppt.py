"""A small, standard-library-only engine for native editable PowerPoint drawings.

All dimensions are design pixels at 100 pixels per inch.  Text ``size`` is also
in design pixels (16 px = 11.52 pt).  Colours are six-digit RGB hex strings.
No image, SVG, chart, or OLE parts are emitted.  Importing this module has no
filesystem side effects and does not register ElementTree namespace prefixes.

    slide = Canvas(width=1600, height=900, title="Editable reconstruction")
    with slide.group("Plot"):
        slide.rect("Panel", 30, 30, 500, 300, fill="F0F7FF")
        slide.line("Curve", 80, 250, 460, 80, color="176BE4", arrow=True)
    save_pptx([slide], "editable.pptx")
"""
from __future__ import annotations

import copy
import math
import os
import re
import tempfile
import zipfile
from contextlib import contextmanager
from datetime import datetime, timezone
from pathlib import Path
from xml.etree import ElementTree as E


EMU = 9144
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
_CORE = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
_DC = "http://purl.org/dc/elements/1.1/"
_DCT = "http://purl.org/dc/terms/"
_XSI = "http://www.w3.org/2001/XMLSchema-instance"
_APP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
_MIN_SPAN = 1 / EMU
_KINDS = frozenset(("rect", "ellipse", "path", "line", "text", "group"))


def node(ns, tag, attrs=None, children=()):
    result = E.Element(f"{{{ns}}}{tag}", {k: str(v) for k, v in (attrs or {}).items()})
    result.extend(children)
    return result


def sub(parent, ns, tag, attrs=None):
    result = node(ns, tag, attrs)
    parent.append(result)
    return result


def xml(element):
    """Serialize with Office-compatible prefixes and no global registration.

    Windows OPC readers require unprefixed Types/Relationships elements. Some
    PowerPoint versions also reject otherwise equivalent ns0/ns1-prefixed
    DrawingML parts, so use the conventional p/a/r prefixes consistently.
    A copied tree uses literal qualified names with root-local declarations;
    ElementTree still handles text/attribute escaping and Unicode encoding.
    """
    prefixes = {
        P: "p", A: "a", R: "r", CT: "ct", REL: "rel",
        _CORE: "cp", _DC: "dc", _DCT: "dcterms", _XSI: "xsi", _APP: "ep",
        "http://www.w3.org/XML/1998/namespace": "xml",
    }
    default_namespace = (CT if element.tag == f"{{{CT}}}Types" else
                         REL if element.tag == f"{{{REL}}}Relationships" else None)
    element = copy.deepcopy(element)
    used_namespaces = set()

    def qualified_name(name, attribute=False):
        if not name.startswith("{"):
            return name
        namespace, local = name[1:].split("}", 1)
        if namespace == default_namespace and not attribute:
            return local
        if namespace not in prefixes:
            raise ValueError(f"Unsupported XML namespace: {namespace}")
        used_namespaces.add(namespace)
        return prefixes[namespace] + ":" + local

    for child in element.iter():
        child.tag = qualified_name(child.tag)
        attributes = {
            qualified_name(key, attribute=True): value
            for key, value in child.attrib.items()
            if key != "xmlns" and not key.startswith("xmlns:")
        }
        child.attrib.clear()
        child.attrib.update(attributes)
    if default_namespace:
        element.set("xmlns", default_namespace)
    for namespace in sorted(used_namespaces, key=prefixes.__getitem__):
        if prefixes[namespace] != "xml":
            element.set("xmlns:" + prefixes[namespace], namespace)
    return E.tostring(element, encoding="utf-8", xml_declaration=True)


def _number(value, label, minimum=None):
    if isinstance(value, bool):
        raise ValueError(f"{label} must be a finite number")
    try:
        value = float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"{label} must be a finite number") from exc
    if not math.isfinite(value) or (minimum is not None and value < minimum):
        raise ValueError(f"Invalid {label}: {value!r}")
    return value


def _colour(value):
    value = str(value).lstrip("#")
    if not re.fullmatch(r"[0-9a-fA-F]{6}", value):
        raise ValueError(f"Expected six-digit RGB colour, got {value!r}")
    return value.upper()


def fill(parent, value=None, gradient=None):
    """Emit an explicit fill, including noFill when no colour was requested."""
    if gradient is not None:
        stops = list(gradient["stops"])
        if len(stops) < 2:
            raise ValueError("A gradient needs at least two stops")
        checked = [(_number(position, "gradient stop", 0), _colour(colour))
                   for position, colour in stops]
        if any(position > 1 for position, _ in checked):
            raise ValueError("Gradient stop positions must be between 0 and 1")
        g = sub(parent, A, "gradFill", {"rotWithShape": "1"})
        stop_list = sub(g, A, "gsLst")
        for position, colour in sorted(checked):
            stop = sub(stop_list, A, "gs", {"pos": round(position * 100000)})
            sub(stop, A, "srgbClr", {"val": colour})
        angle = _number(gradient.get("angle", 0), "gradient angle") % 360
        sub(g, A, "lin", {"ang": round(angle * 60000) % 21600000, "scaled": "1"})
    elif value is not None:
        sub(sub(parent, A, "solidFill"), A, "srgbClr", {"val": _colour(value)})
    else:
        sub(parent, A, "noFill")


def bounds(item):
    """Unrotated bounds; a zero geometric span is represented by one EMU."""
    if item["kind"] == "group":
        boxes = [bounds(child) for child in item["children"]]
        if not boxes:
            return 0, 0, _MIN_SPAN, _MIN_SPAN
        x, y = min(b[0] for b in boxes), min(b[1] for b in boxes)
        return (x, y, max(b[0] + b[2] for b in boxes) - x,
                max(b[1] + b[3] for b in boxes) - y)
    if item["kind"] in ("path", "line"):
        points = item["points"]
        x, y = min(p[0] for p in points), min(p[1] for p in points)
        return (x, y, max(_MIN_SPAN, max(p[0] for p in points) - x),
                max(_MIN_SPAN, max(p[1] for p in points) - y))
    return item["x"], item["y"], max(_MIN_SPAN, item["w"]), max(_MIN_SPAN, item["h"])


class Canvas:
    """One slide of native shapes, with independent dimensions and object tree."""

    def __init__(self, width=1600, height=900, title=""):
        self.width = _number(width, "slide width", _MIN_SPAN)
        self.height = _number(height, "slide height", _MIN_SPAN)
        self.title = str(title)
        self.shapes = []
        self._stack = [self.shapes]

    def add(self, kind, name, **kwargs):
        if kind not in _KINDS:
            raise ValueError(f"Unsupported native object kind: {kind!r}")
        result = dict(kind=kind, name=str(name), **kwargs)
        self._stack[-1].append(result)
        return result

    @contextmanager
    def group(self, name):
        result = self.add("group", name, children=[])
        self._stack.append(result["children"])
        try:
            yield self
        finally:
            self._stack.pop()

    def _box(self, kind, name, x, y, w, h, **kwargs):
        return self.add(kind, name, x=_number(x, "x"), y=_number(y, "y"),
                        w=_number(w, "width", 0), h=_number(h, "height", 0), **kwargs)

    def rect(self, name, x, y, w, h, fill=None, stroke=None, width=1,
             radius=0, dash=False, gradient=None):
        return self._box("rect", name, x, y, w, h, fill=fill, stroke=stroke,
                         width=_number(width, "stroke width", 0),
                         radius=_number(radius, "corner radius", 0),
                         dash=bool(dash), gradient=copy.deepcopy(gradient))

    def ellipse(self, name, x, y, w, h, fill=None, stroke=None, width=1):
        return self._box("ellipse", name, x, y, w, h, fill=fill, stroke=stroke,
                         width=_number(width, "stroke width", 0))

    def path(self, name, points, fill=None, stroke=None, width=1, close=False):
        points = [(_number(px, "point x"), _number(py, "point y")) for px, py in points]
        if len(points) < 2:
            raise ValueError("A path needs at least two points")
        return self.add("path", name, points=points, fill=fill, stroke=stroke,
                        width=_number(width, "stroke width", 0), close=bool(close))

    def polygon(self, name, points, fill=None, stroke=None, width=1):
        return self.path(name, points, fill=fill, stroke=stroke, width=width, close=True)

    def line(self, name, x1, y1, x2, y2, color="000000", width=1,
             arrow=False, dash=False):
        """Draw in point order; True adds an end arrow, 'both' adds two."""
        if arrow is not True and arrow is not False and arrow != "both":
            raise ValueError("arrow must be False, True, or 'both'")
        return self.add("line", name,
                        points=[(_number(x1, "start x"), _number(y1, "start y")),
                                (_number(x2, "end x"), _number(y2, "end y"))],
                        stroke=color, width=_number(width, "stroke width", 0),
                        arrow=arrow, dash=bool(dash))

    def text(self, name, text, x, y, w, h, size=16, bold=False,
             color="071143", align="center", font="Times New Roman",
             rotation=0, italic=False):
        if align not in ("left", "center", "right"):
            raise ValueError("align must be 'left', 'center', or 'right'")
        return self._box("text", name, x, y, w, h, text=str(text),
                         size=_number(size, "font size", _MIN_SPAN),
                         bold=bool(bold), color=color, align=align, font=str(font),
                         rotation=_number(rotation, "text rotation"), italic=bool(italic))

    def transformed_group(self, item, x, y, scale, source_x=0, source_y=0):
        """Append an independent scaled copy; coordinates refer to source origin."""
        x, y = _number(x, "destination x"), _number(y, "destination y")
        source_x, source_y = _number(source_x, "source x"), _number(source_y, "source y")
        scale = _number(scale, "scale", _MIN_SPAN)
        result = copy.deepcopy(item)

        def change(shape):
            if shape["kind"] == "group":
                for child in shape["children"]:
                    change(child)
            elif shape["kind"] in ("path", "line"):
                shape["points"] = [(x + (px - source_x) * scale,
                                    y + (py - source_y) * scale)
                                   for px, py in shape["points"]]
                shape["width"] = shape.get("width", 1) * scale
            else:
                shape["x"] = x + (shape["x"] - source_x) * scale
                shape["y"] = y + (shape["y"] - source_y) * scale
                for key in ("w", "h", "size", "width", "radius"):
                    if key in shape:
                        shape[key] *= scale

        change(result)
        self._stack[-1].append(result)
        return result

    def slide_xml(self):
        if len(self._stack) != 1:
            raise ValueError("Finish all group contexts before saving a slide")
        root = node(P, "sld")
        common = sub(root, P, "cSld", {"name": self.title})
        background = sub(sub(common, P, "bg"), P, "bgPr")
        fill(background, "FFFFFF")
        sub(background, A, "effectLst")
        tree = _shape_tree(common, self.width, self.height)
        counter = [1]
        for item in self.shapes:
            _emit(tree, item, counter)
        sub(sub(root, P, "clrMapOvr"), A, "masterClrMapping")
        return xml(root)


def _transform(parent, x, y, w, h, rotation=0, group=False):
    attrs = {"rot": round((rotation % 360) * 60000) % 21600000} if rotation else {}
    transform = sub(parent, A, "xfrm", attrs)
    offset = {"x": round(x * EMU), "y": round(y * EMU)}
    extent = {"cx": max(1, round(w * EMU)), "cy": max(1, round(h * EMU))}
    sub(transform, A, "off", offset)
    sub(transform, A, "ext", extent)
    if group:
        # Children retain absolute coordinates. Matching off/chOff and ext/chExt
        # make this transform an identity, including nested groups and copies.
        sub(transform, A, "chOff", offset)
        sub(transform, A, "chExt", extent)


def _shape_tree(common, width, height):
    tree = sub(common, P, "spTree")
    nonvisual = sub(tree, P, "nvGrpSpPr")
    sub(nonvisual, P, "cNvPr", {"id": 1, "name": ""})
    sub(nonvisual, P, "cNvGrpSpPr")
    sub(nonvisual, P, "nvPr")
    _transform(sub(tree, P, "grpSpPr"), 0, 0, width, height, group=True)
    return tree


def _emit(parent, item, counter):
    kind = item["kind"]
    if kind not in _KINDS:
        raise ValueError(f"Unsupported native object kind: {kind!r}")
    counter[0] += 1
    is_group = kind == "group"
    shape = sub(parent, P, "grpSp" if is_group else "sp")
    nonvisual = sub(shape, P, "nvGrpSpPr" if is_group else "nvSpPr")
    sub(nonvisual, P, "cNvPr", {"id": counter[0], "name": item["name"]})
    sub(nonvisual, P, "cNvGrpSpPr" if is_group else "cNvSpPr")
    sub(nonvisual, P, "nvPr")
    properties = sub(shape, P, "grpSpPr" if is_group else "spPr")
    x, y, w, h = bounds(item)
    _transform(properties, x, y, w, h, item.get("rotation", 0), is_group)
    if is_group:
        for child in item["children"]:
            _emit(shape, child, counter)
        return
    has_stroke = item.get("stroke") is not None and item.get("width", 1) > 0
    if kind in ("path", "line"):
        geometry = sub(properties, A, "custGeom")
        for tag in ("avLst", "gdLst", "ahLst", "cxnLst"):
            sub(geometry, A, tag)
        sub(geometry, A, "rect", {"l": "l", "t": "t", "r": "r", "b": "b"})
        paths = sub(geometry, A, "pathLst")
        path = sub(paths, A, "path", {
            "w": max(1, round(w * EMU)), "h": max(1, round(h * EMU)),
            "fill": "norm" if item.get("fill") is not None else "none",
            "stroke": "1" if has_stroke else "0", "extrusionOk": "0"})
        # Use actual ordered point coordinates, never preset line geometry.
        # A descending line keeps its slope and the arrow stays on its endpoint.
        for index, (px, py) in enumerate(item["points"]):
            sub(sub(path, A, "moveTo" if index == 0 else "lnTo"), A, "pt",
                {"x": round((px - x) * EMU), "y": round((py - y) * EMU)})
        if item.get("close"):
            sub(path, A, "close")
    else:
        preset = "ellipse" if kind == "ellipse" else "roundRect" if item.get("radius") else "rect"
        adjustments = sub(sub(properties, A, "prstGeom", {"prst": preset}), A, "avLst")
        if preset == "roundRect":
            sub(adjustments, A, "gd", {"name": "adj", "fmla":
                f"val {min(50000, round(item['radius'] / min(w, h) * 100000))}"})
    fill(properties, item.get("fill"), item.get("gradient"))
    line = sub(properties, A, "ln", {"w": max(1, round(item.get("width", 1) * EMU)),
                                   "cap": "rnd" if kind == "path" else "flat"})
    fill(line, item.get("stroke") if has_stroke else None)
    if has_stroke:
        sub(line, A, "prstDash", {"val": "dash" if item.get("dash") else "solid"})
        if kind == "path":
            sub(line, A, "round")
        if item.get("arrow"):
            sub(line, A, "headEnd", {"type": "triangle" if item["arrow"] == "both" else "none",
                                     "w": "med", "len": "med"})
            sub(line, A, "tailEnd", {"type": "triangle", "w": "med", "len": "med"})
    if kind == "text":
        _emit_text(shape, item)


def _emit_text(shape, item):
    body = sub(shape, P, "txBody")
    properties = sub(body, A, "bodyPr", {"wrap": "none", "lIns": 0, "rIns": 0,
                                        "tIns": 0, "bIns": 0, "anchor": "ctr"})
    sub(properties, A, "noAutofit")
    sub(body, A, "lstStyle")
    size = min(400000, max(100, round(item["size"] * 72)))
    for textline in item["text"].split("\n"):
        para = sub(body, A, "p")
        sub(para, A, "pPr", {"algn": {"left": "l", "center": "ctr", "right": "r"}[item["align"]]})
        run = sub(para, A, "r")
        props = sub(run, A, "rPr", {"lang": "en-US", "sz": size,
                                    "b": int(item["bold"]), "i": int(item.get("italic", False)),
                                    "dirty": "0"})
        fill(props, item["color"])
        for tag, font in (("latin", item["font"]), ("ea", "Microsoft YaHei"), ("cs", item["font"])):
            sub(props, A, tag, {"typeface": font})
        sub(run, A, "t", {"{http://www.w3.org/XML/1998/namespace}space": "preserve"}).text = textline
        sub(para, A, "endParaRPr", {"lang": "en-US", "sz": size})


def _relationships(entries):
    return xml(node(REL, "Relationships", children=[
        node(REL, "Relationship", {"Id": ident,
             "Type": kind if kind.startswith("http://") else R + "/" + kind,
             "Target": target})
        for ident, kind, target in entries]))


def _theme():
    theme = node(A, "theme", {"name": "Native editable shapes"})
    elements = sub(theme, A, "themeElements")
    scheme = sub(elements, A, "clrScheme", {"name": "Diagram"})
    for name, colour in (("dk1", "000000"), ("lt1", "FFFFFF"), ("dk2", "071143"),
                         ("lt2", "EEF7FF"), ("accent1", "1671E8"), ("accent2", "F57D16"),
                         ("accent3", "2CAC43"), ("accent4", "8A36DC"), ("accent5", "11B9D3"),
                         ("accent6", "F5C840"), ("hlink", "0563C1"), ("folHlink", "954F72")):
        sub(sub(scheme, A, name), A, "srgbClr", {"val": colour})
    fonts = sub(elements, A, "fontScheme", {"name": "Diagram fonts"})
    for tag in ("majorFont", "minorFont"):
        font = sub(fonts, A, tag)
        sub(font, A, "latin", {"typeface": "Times New Roman"})
        sub(font, A, "ea", {"typeface": "Microsoft YaHei"})
        sub(font, A, "cs", {"typeface": "Arial"})
    styles = sub(elements, A, "fmtScheme", {"name": "Native"})
    fills = sub(styles, A, "fillStyleLst")
    for _ in range(3):
        sub(sub(fills, A, "solidFill"), A, "schemeClr", {"val": "phClr"})
    lines = sub(styles, A, "lnStyleLst")
    for width in (9525, 19050, 28575):
        line = sub(lines, A, "ln", {"w": width, "cap": "flat", "cmpd": "sng", "algn": "ctr"})
        sub(sub(line, A, "solidFill"), A, "schemeClr", {"val": "phClr"})
        sub(line, A, "prstDash", {"val": "solid"})
        sub(line, A, "miter", {"lim": 800000})
    effects = sub(styles, A, "effectStyleLst")
    for _ in range(3):
        sub(sub(effects, A, "effectStyle"), A, "effectLst")
    backgrounds = sub(styles, A, "bgFillStyleLst")
    for _ in range(3):
        sub(sub(backgrounds, A, "solidFill"), A, "schemeClr", {"val": "phClr"})
    return xml(theme)


def _master_and_layout(width, height):
    master = node(P, "sldMaster")
    _shape_tree(sub(master, P, "cSld"), width, height)
    sub(master, P, "clrMap", dict(bg1="lt1", tx1="dk1", bg2="lt2", tx2="dk2",
        accent1="accent1", accent2="accent2", accent3="accent3", accent4="accent4",
        accent5="accent5", accent6="accent6", hlink="hlink", folHlink="folHlink"))
    sub(sub(master, P, "sldLayoutIdLst"), P, "sldLayoutId",
        {"id": 2147483649, f"{{{R}}}id": "rId1"})
    styles = sub(master, P, "txStyles")
    for tag in ("titleStyle", "bodyStyle", "otherStyle"):
        sub(styles, P, tag)
    layout = node(P, "sldLayout", {"type": "blank", "preserve": "1"})
    _shape_tree(sub(layout, P, "cSld", {"name": "Blank"}), width, height)
    sub(sub(layout, P, "clrMapOvr"), A, "masterClrMapping")
    return xml(master), xml(layout)


def save_pptx(slides, output):
    """Atomically save same-sized Canvas slides; return the output Path.

    PowerPoint supports slide dimensions from 1 to 56 inches, corresponding to
    100 through 5600 design pixels on each side.  Notes are absent; notesSz is
    still supplied as a standard portrait notes-page size for Office readers.
    """
    slides = list(slides)
    if not slides or any(not isinstance(slide, Canvas) for slide in slides):
        raise ValueError("slides must contain at least one Canvas")
    width, height = slides[0].width, slides[0].height
    slide_width, slide_height = round(width * EMU), round(height * EMU)
    if not all(914400 <= size <= 51206400 for size in (slide_width, slide_height)):
        raise ValueError("PowerPoint slide dimensions must be between 100 and 5600 design pixels")
    if any(round(slide.width * EMU) != slide_width or round(slide.height * EMU) != slide_height
           for slide in slides):
        raise ValueError("All slides in a presentation must have the same dimensions")
    # Serialize all shapes before touching an existing output file.
    serialized = [slide.slide_xml() for slide in slides]
    types = node(CT, "Types")
    sub(types, CT, "Default", {"Extension": "rels", "ContentType": "application/vnd.openxmlformats-package.relationships+xml"})
    sub(types, CT, "Default", {"Extension": "xml", "ContentType": "application/xml"})
    overrides = {
        "/ppt/presentation.xml": "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
        "/ppt/slideMasters/slideMaster1.xml": "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
        "/ppt/slideLayouts/slideLayout1.xml": "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
        "/ppt/theme/theme1.xml": "application/vnd.openxmlformats-officedocument.theme+xml",
        "/docProps/core.xml": "application/vnd.openxmlformats-package.core-properties+xml",
        "/docProps/app.xml": "application/vnd.openxmlformats-officedocument.extended-properties+xml",
    }
    for index in range(1, len(slides) + 1):
        overrides[f"/ppt/slides/slide{index}.xml"] = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
    for part, content_type in overrides.items():
        sub(types, CT, "Override", {"PartName": part, "ContentType": content_type})
    presentation = node(P, "presentation", {"saveSubsetFonts": "1"})
    sub(sub(presentation, P, "sldMasterIdLst"), P, "sldMasterId",
        {"id": 2147483648, f"{{{R}}}id": "rId1"})
    ids = sub(presentation, P, "sldIdLst")
    for index in range(len(slides)):
        sub(ids, P, "sldId", {"id": 256 + index, f"{{{R}}}id": f"rId{index + 2}"})
    sub(presentation, P, "sldSz", {"cx": slide_width, "cy": slide_height, "type": "custom"})
    sub(presentation, P, "notesSz", {"cx": 6858000, "cy": 9144000})
    master, layout = _master_and_layout(width, height)
    core = node(_CORE, "coreProperties", {"xmlns:dcterms": _DCT})
    sub(core, _DC, "title").text = slides[0].title or "Editable native drawing"
    sub(core, _DC, "creator").text = "Native PowerPoint drawing engine"
    sub(core, _CORE, "lastModifiedBy").text = "Native PowerPoint drawing engine"
    stamp = datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")
    for tag in ("created", "modified"):
        sub(core, _DCT, tag, {f"{{{_XSI}}}type": "dcterms:W3CDTF"}).text = stamp
    app = node(_APP, "Properties")
    sub(app, _APP, "Application").text = "Native PowerPoint drawing engine"
    sub(app, _APP, "PresentationFormat").text = "Custom"
    sub(app, _APP, "Slides").text = str(len(slides))
    sub(app, _APP, "Notes").text = "0"
    sub(app, _APP, "HiddenSlides").text = "0"
    parts = {
        "[Content_Types].xml": xml(types),
        "_rels/.rels": _relationships([
            ("rId1", "officeDocument", "ppt/presentation.xml"),
            ("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"),
            ("rId3", "extended-properties", "docProps/app.xml")]),
        "ppt/presentation.xml": xml(presentation),
        "ppt/_rels/presentation.xml.rels": _relationships([
            ("rId1", "slideMaster", "slideMasters/slideMaster1.xml")] + [
            (f"rId{index + 2}", "slide", f"slides/slide{index + 1}.xml")
            for index in range(len(slides))]),
        "ppt/slideMasters/slideMaster1.xml": master,
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _relationships([
            ("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"),
            ("rId2", "theme", "../theme/theme1.xml")]),
        "ppt/slideLayouts/slideLayout1.xml": layout,
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _relationships([
            ("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")]),
        "ppt/theme/theme1.xml": _theme(),
        "docProps/core.xml": xml(core),
        "docProps/app.xml": xml(app),
    }
    for index, data in enumerate(serialized, 1):
        parts[f"ppt/slides/slide{index}.xml"] = data
        parts[f"ppt/slides/_rels/slide{index}.xml.rels"] = _relationships([
            ("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml")])
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(prefix=".native-ppt-", suffix=".tmp", dir=output.parent, delete=False) as temp:
        temporary = Path(temp.name)
    try:
        with zipfile.ZipFile(temporary, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for name, data in parts.items():
                archive.writestr(name, data)
        os.replace(temporary, output)
    finally:
        temporary.unlink(missing_ok=True)
    return output


__all__ = ["Canvas", "save_pptx", "bounds", "EMU"]
