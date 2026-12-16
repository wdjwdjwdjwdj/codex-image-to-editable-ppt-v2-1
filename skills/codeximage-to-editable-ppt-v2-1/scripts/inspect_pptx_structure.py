#!/usr/bin/env python3
"""Offline evidence of slide-local PPTX structure, not a rendered QA pass."""
from __future__ import annotations

import argparse
from collections import Counter
import json
import math
from pathlib import Path, PurePosixPath
import posixpath
import sys
from urllib.parse import unquote, urlsplit
import xml.etree.ElementTree as ET
import zipfile

RASTER = {".bmp", ".gif", ".jpeg", ".jpg", ".jxr", ".png", ".tif", ".tiff", ".webp"}
VECTOR = {".emf", ".svg", ".wmf"}
MAX_XML_BYTES = 8 * 1024 * 1024
MAX_MEMBERS = 100_000
MAX_UNION_BOXES = 256
IDENTITY = (1, 0, 0, 1, 0, 0)


class DeckError(Exception):
    """An unreadable or ambiguous package structure."""


def kind(node):
    return node.tag.rsplit("}", 1)[-1] if node is not None else ""


def child(node, tag):
    return next((c for c in node if kind(c) == tag), None) if node is not None else None


def descendants(node, tag):
    return (c for c in node.iter() if kind(c) == tag) if node is not None else iter(())


def relation_id(node, name="id"):
    # Never confuse a slide's own integer XML id with its relationship id.
    return next((v for k, v in node.attrib.items()
                 if k.split("}")[0].endswith("/relationships") and k.endswith("}" + name)), None)


def has_text(node):
    return any((t.text or "").strip() for t in descendants(node, "t"))


class Package:
    def __init__(self, zf):
        self.zf = zf
        entries = zf.infolist()
        if len(entries) > MAX_MEMBERS:
            raise DeckError("Package has too many entries.")
        self.entries = {i.filename: i for i in entries}
        if len(self.entries) != len(entries):
            raise DeckError("Package contains duplicate ZIP member names.")
        types = self.xml("[Content_Types].xml")
        self.defaults = {c.get("Extension", "").lower(): c.get("ContentType", "")
                         for c in types if kind(c) == "Default"}
        self.overrides = {unquote(c.get("PartName", "")).lstrip("/"): c.get("ContentType", "")
                          for c in types if kind(c) == "Override"}

    def xml(self, part):
        info = self.entries.get(part)
        if info is None:
            raise DeckError(f"Required OOXML part is missing: {part}")
        if info.file_size > MAX_XML_BYTES:
            raise DeckError(f"OOXML part exceeds read limit: {part}")
        with self.zf.open(info) as handle:
            data = handle.read(MAX_XML_BYTES + 1)
        safe = data.replace(b"\0", b"").upper()
        if len(data) > MAX_XML_BYTES or b"<!DOCTYPE" in safe or b"<!ENTITY" in safe:
            raise DeckError(f"Unsupported XML declaration or size: {part}")
        return ET.fromstring(data)

    def rels(self, part):
        folder, basename = posixpath.split(part)
        name = posixpath.join(folder, "_rels", basename + ".rels")
        if name not in self.entries:
            return {}
        result = {}
        for node in self.xml(name):
            if kind(node) != "Relationship":
                continue
            key = node.get("Id")
            if not key or key in result:
                raise DeckError(f"Missing or duplicate OOXML relationship id: {name}")
            typ = node.get("Type", "").rsplit("/", 1)[-1]
            if node.get("TargetMode", "Internal").lower() == "external":
                result[key] = typ, None
                continue
            target = node.get("Target", "")
            uri = urlsplit(target)
            path = unquote(uri.path)
            if uri.scheme or uri.netloc or uri.query or uri.fragment or "\\" in path or not path:
                result[key] = typ, None
                continue
            resolved = posixpath.normpath(path.lstrip("/") if path.startswith("/")
                                          else posixpath.join(folder, path))
            result[key] = typ, resolved if resolved in self.entries else None
        return result

    def image_kind(self, target):
        ext = PurePosixPath(target).suffix.lower()
        mime = self.overrides.get(target, self.defaults.get(ext.lstrip("."), "")).lower()
        if ext in VECTOR or mime in {"image/svg+xml", "image/x-emf", "image/x-wmf", "image/emf", "image/wmf"}:
            return "vector"
        if ext in RASTER or mime in {"image/png", "image/jpeg", "image/gif", "image/bmp", "image/webp",
                                     "image/tiff", "image/vnd.ms-photo"}:
            return "raster"
        return "unknown"


def multiply(m, n):
    a, b, c, d, x, y = m
    e, f, g, h, u, v = n
    return a*e+c*f, b*e+d*f, a*g+c*h, b*g+d*h, a*u+c*v+x, b*u+d*v+y


def shift(x, y):
    return 1, 0, 0, 1, x, y


def pair(node, keys):
    if node is None:
        raise ValueError("missing transform field")
    return tuple(int(node.attrib[k]) for k in keys)


def transform(node, group=False):
    """Map the unit's own box orientation, or group child coordinates."""
    x, y = pair(child(node, "off"), ("x", "y"))
    w, h = pair(child(node, "ext"), ("cx", "cy"))
    if w <= 0 or h <= 0:
        raise ValueError("nonpositive box")
    a = math.radians(int(node.get("rot", 0)) / 60000)
    c, s = math.cos(a), math.sin(a)
    fx = -1 if node.get("flipH") in ("1", "true") else 1
    fy = -1 if node.get("flipV") in ("1", "true") else 1
    around = multiply(shift(x+w/2, y+h/2),
                      multiply((c*fx, s*fx, -s*fy, c*fy, 0, 0), shift(-w/2, -h/2)))
    if not group:
        return around, w, h
    u, v = pair(child(node, "chOff"), ("x", "y"))
    cw, ch = pair(child(node, "chExt"), ("cx", "cy"))
    if cw <= 0 or ch <= 0:
        raise ValueError("nonpositive group child box")
    return multiply(around, multiply((w/cw, 0, 0, h/ch, 0, 0), shift(-u, -v)))


def footprint(matrix, w, h, slide_w, slide_h):
    a, b, c, d, x, y = matrix
    polygon = [(a*i+c*j+x, b*i+d*j+y) for i, j in [(0, 0), (w, 0), (w, h), (0, h)]]
    for dim, bound, sign in [(0, 0, 1), (1, 0, 1), (0, slide_w, -1), (1, slide_h, -1)]:
        if not polygon:
            return 0.0, None
        clipped = []
        prev = polygon[-1]
        for curr in polygon:
            inp, inc = sign*(prev[dim]-bound) >= 0, sign*(curr[dim]-bound) >= 0
            if inp != inc:
                t = (bound-prev[dim])/(curr[dim]-prev[dim])
                clipped.append(tuple(u+t*(v-u) for u, v in zip(prev, curr)))
            if inc:
                clipped.append(curr)
            prev = curr
        polygon = clipped
    if not polygon:
        return 0.0, None
    area = abs(sum(x*v-y*u for (x, y), (u, v) in zip(polygon, polygon[1:]+polygon[:1]))) / 2
    epsilon = max(abs(a), abs(b), abs(c), abs(d), 1.0) * 1e-10
    axis_aligned = (abs(b) <= epsilon and abs(c) <= epsilon) or (abs(a) <= epsilon and abs(d) <= epsilon)
    rect = None
    if axis_aligned and area > 0:
        xs, ys = zip(*polygon)
        rect = min(xs), min(ys), max(xs), max(ys)
    return min(1.0, area / (slide_w*slide_h)), rect


def rect_union_area(boxes):
    """Area of clipped axis-aligned footprints, counting overlaps once."""
    edges = sorted({x for left, _, right, _ in boxes for x in (left, right)})
    area = 0.0
    for left, right in zip(edges, edges[1:]):
        intervals = sorted((y0, y1) for x0, y0, x1, y1 in boxes if x0 < right and x1 > left)
        if not intervals:
            continue
        start, end = intervals[0]
        height = 0.0
        for low, high in intervals[1:]:
            if low > end:
                height += end - start
                start, end = low, high
            else:
                end = max(end, high)
        height += end - start
        area += (right - left) * height
    return area


def picture_source(pkg, rels, fill):
    # Prefer the actual vector representation over its PNG compatibility fallback.
    possible = list(descendants(fill, "svgBlip")) + list(descendants(fill, "blip"))
    for n in possible:
        rid = relation_id(n, "embed")
        typ, path = rels.get(rid, ("", None))
        if typ == "image" and path:
            return pkg.image_kind(path)
    return "unresolved"


def inspect_slide(pkg, part, slide_w, slide_h, threshold):
    root, rels = pkg.xml(part), pkg.rels(part)
    if kind(root) != "sld":
        raise DeckError(f"Slide has the wrong XML element: {part}")
    scene = child(root, "cSld")
    tree = child(scene, "spTree")
    if tree is None:
        raise DeckError(f"Slide lacks a shape tree: {part}")
    stats = Counter({k: 0 for k in ("native_text_objects", "native_shapes", "native_tables", "native_table_cells",
                                   "nonempty_table_cells", "native_charts", "charts_with_embedded_workbook",
                                   "raster_objects", "vector_objects")})
    raster, boxes, oblique, notes = [], [], [], set()
    shape_id = 0

    def image(fill, label, frac, rect):
        category = picture_source(pkg, rels, fill)
        if category in ("unresolved", "unknown"):
            notes.add(f"{category}_image_reference")
        elif category == "vector":
            stats["vector_objects"] += 1
        else:
            stats["raster_objects"] += 1
            if rect is not None:
                boxes.append(rect)
            elif frac is not None and frac > 0.0:
                oblique.append(frac)
            if frac is None:
                notes.add("raster_coverage_unknown")
            elif frac >= threshold:
                notes.add("large_raster_requires_review")
            raster.append({"object": label, "canvas_box_fraction":
                           round(frac, 6) if frac is not None else None})

    def frame(node):
        graphic = child(child(node, "graphic"), "graphicData")
        table = child(graphic, "tbl")
        if table is not None:
            cells = [cell for row in table if kind(row) == "tr" for cell in row if kind(cell) == "tc"]
            stats["native_tables"] += 1
            stats["native_table_cells"] += len(cells)
            stats["nonempty_table_cells"] += sum(has_text(child(cell, "txBody")) for cell in cells)
        chart = next((c for c in graphic if kind(c) in ("chart", "chartEx")), None) if graphic is not None else None
        if chart is None:
            return
        typ, target = rels.get(relation_id(chart), ("", None))
        if typ not in ("chart", "chartEx") or not target:
            notes.add("unresolved_chart_reference")
            return
        xml = pkg.xml(target)
        if kind(xml) != "chartSpace":
            notes.add("unresolved_chart_reference")
            return
        stats["native_charts"] += 1
        chart_rels = pkg.rels(target)
        for ref in descendants(xml, "externalData"):
            typ, target = chart_rels.get(relation_id(ref), ("", None))
            if typ == "package" and target and PurePosixPath(target).suffix.lower() in {".xlsx", ".xlsm", ".xlsb", ".xls"}:
                stats["charts_with_embedded_workbook"] += 1
                break

    def visit(parent, axes):
        nonlocal shape_id
        for node in parent:
            tag = kind(node)
            if tag == "AlternateContent":
                # Different clients can pick different branches; do not double-count.
                notes.add("alternate_content_requires_review")
                branch = child(node, "Fallback")
                if branch is None:
                    branch = child(node, "Choice")
                if branch is not None:
                    visit(branch, axes)
                continue
            if tag == "grpSp":
                group = None
                if axes is not None:
                    try:
                        group = multiply(axes, transform(child(child(node, "grpSpPr"), "xfrm"), True))
                    except (ValueError, KeyError, OverflowError):
                        pass
                visit(node, group)
                continue
            if tag not in ("sp", "cxnSp", "pic", "graphicFrame"):
                continue
            shape_id += 1
            if tag == "graphicFrame":
                frame(node)
                continue
            shape = child(node, "spPr")
            fill = child(node, "blipFill") if tag == "pic" else child(shape, "blipFill")
            if tag in ("sp", "cxnSp"):
                stats["native_shapes"] += 1
                stats["native_text_objects"] += int(has_text(child(node, "txBody")))
            if fill is not None:
                frac, rect = None, None
                if axes is not None:
                    try:
                        m, w, h = transform(child(shape, "xfrm"))
                        frac, rect = footprint(multiply(axes, m), w, h, slide_w, slide_h)
                    except (ValueError, KeyError, OverflowError):
                        pass
                image(fill, shape_id, frac, rect)

    bg = child(child(scene, "bg"), "bgPr")
    fill = child(bg, "blipFill")
    if fill is not None:
        image(fill, "slide_background", 1.0, (0, 0, slide_w, slide_h))
    visit(tree, IDENTITY)
    union = upper = None
    if len(boxes) <= MAX_UNION_BOXES:
        union = min(1.0, rect_union_area(boxes) / (slide_w * slide_h))
        combined_bound = min(1.0, math.fsum((union, *oblique)))
        if "large_raster_requires_review" not in notes:
            if len(boxes) >= 2 and union >= threshold:
                notes.add("raster_mosaic_candidate_requires_review")
            elif oblique and len(boxes) + len(oblique) >= 2:
                # The rectangular members' exact union, plus the individual
                # clipped oblique areas, is an upper bound, not a polygon union.
                # Round-off guard only for the threshold comparison, not the report.
                if combined_bound >= threshold - 1e-12:
                    notes.add("non_axis_aligned_raster_union_requires_review")
        if "raster_coverage_unknown" not in notes:
            upper = combined_bound
    else:
        notes.add("raster_mosaic_not_checked_over_limit")
    return {**stats, "raster_geometry": raster, "axis_aligned_raster_union_fraction":
            round(union, 6) if union is not None else None, "raster_union_upper_bound_fraction":
            round(upper, 6) if upper is not None else None, "review_flags": sorted(notes)}


def inspect(path, threshold=0.95):
    with zipfile.ZipFile(path) as zf:
        pkg = Package(zf)
        mains = [target for typ, target in pkg.rels("").values() if typ == "officeDocument" and target]
        if len(mains) != 1:
            raise DeckError("Expected one readable presentation root relationship.")
        presentation_part = mains[0]
        presentation = pkg.xml(presentation_part)
        if kind(presentation) != "presentation":
            raise DeckError("Office document is not a presentation.")
        w, h = pair(child(presentation, "sldSz"), ("cx", "cy"))
        if w <= 0 or h <= 0:
            raise DeckError("Slide size must be positive.")
        rels = pkg.rels(presentation_part)
        slides = []
        for n in descendants(child(presentation, "sldIdLst"), "sldId"):
            typ, target = rels.get(relation_id(n), ("", None))
            if typ != "slide" or not target:
                raise DeckError("Presentation has an unresolved slide relationship.")
            slides.append({"slide": len(slides)+1, **inspect_slide(pkg, target, w, h, threshold)})
    if not slides:
        raise DeckError("Presentation has no slides.")
    return {"schema": 1, "slide_size_emu": [w, h], "large_raster_fraction": threshold,
            "review_required": any(s["review_flags"] for s in slides), "slides": slides}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--large-raster-fraction", type=float, default=.95, metavar="FRACTION")
    parser.add_argument("--fail-on-review", action="store_true", help="Exit 1 when manual structure review is needed.")
    args = parser.parse_args()
    if not 0 < args.large_raster_fraction <= 1:
        parser.error("large-raster-fraction must be greater than 0 and at most 1")
    try:
        report = inspect(args.pptx, args.large_raster_fraction)
    except (DeckError, OSError, RuntimeError, ValueError, KeyError, OverflowError, ET.ParseError,
            zipfile.BadZipFile, NotImplementedError) as exc:
        print(f"Cannot inspect presentation: {exc}", file=sys.stderr)
        return 2
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return int(args.fail_on_review and report["review_required"])


if __name__ == "__main__":
    sys.exit(main())
