"""Read the text of shapes (text boxes, callouts, equations) from a workbook's drawing parts."""
from __future__ import annotations

import posixpath
import zipfile
import xml.etree.ElementTree as ET

from ..model.shapes import Shape, set_shapes

_XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
_PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def _rels_part(part: str) -> str:
    d, f = posixpath.split(part)
    return posixpath.join(d, "_rels", f + ".rels")


def _drawing_parts(z: zipfile.ZipFile, sheet_part: str, names: set) -> list[str]:
    rels = _rels_part(sheet_part)
    if rels not in names:
        return []
    out = []
    for rel in ET.fromstring(z.read(rels)).iter(f"{_PKG_REL}Relationship"):
        if not (rel.get("Type") or "").endswith("/drawing") or rel.get("TargetMode") == "External":
            continue
        t = rel.get("Target") or ""
        t = t[1:] if t.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(sheet_part), t))
        if t in names:
            out.append(t)
    return out


def _children(el):
    """Child elements, taking only the Fallback branch of mc:AlternateContent."""
    for ch in el:
        if ch.tag == f"{_MC}AlternateContent":
            fb = ch.find(f"{_MC}Fallback")
            if fb is None:
                fb = ch.find(f"{_MC}Choice")
            if fb is not None:
                yield from _children(fb)
        else:
            yield ch


def _sp_text(sp) -> str:
    body = sp.find(f"{_XDR}txBody")
    if body is None:
        return ""
    paras = []
    for p in body.iter(f"{_A}p"):
        parts = []
        for ch in p:
            if ch.tag in (f"{_A}r", f"{_A}fld"):
                t = ch.find(f"{_A}t")
                if t is not None and t.text:
                    parts.append(t.text)
            elif ch.tag == f"{_A}br":
                parts.append("\n")
        paras.append("".join(parts))
    return "\n".join(paras).strip()


def _collect(el, texts: list, names: list):
    """Text of every visible xdr:sp under el (descending into groups), in document order."""
    for ch in _children(el):
        if ch.tag in (f"{_XDR}sp", f"{_XDR}grpSp"):
            pr = ch.find(f"{_XDR}nvSpPr/{_XDR}cNvPr") if ch.tag == f"{_XDR}sp" else \
                ch.find(f"{_XDR}nvGrpSpPr/{_XDR}cNvPr")
            if pr is not None:
                if pr.get("hidden") in ("1", "true"):
                    continue
                if pr.get("name"):
                    names.append(pr.get("name"))
            if ch.tag == f"{_XDR}sp":
                t = _sp_text(ch)
                if t:
                    texts.append(t)
            else:
                _collect(ch, texts, names)


def _marker(el, tag: str):
    m = el.find(f"{_XDR}{tag}")
    if m is None:
        return None
    try:
        return int(m.findtext(f"{_XDR}row")) + 1, int(m.findtext(f"{_XDR}col")) + 1, \
            int(m.findtext(f"{_XDR}rowOff") or 0), int(m.findtext(f"{_XDR}colOff") or 0)
    except (TypeError, ValueError):
        return None


def parse_drawing(data: bytes) -> list[Shape]:
    out = []
    for anchor in _children(ET.fromstring(data)):
        if anchor.tag not in (f"{_XDR}twoCellAnchor", f"{_XDR}oneCellAnchor"):
            continue  # absoluteAnchor has no cell to show it at
        start = _marker(anchor, "from")
        if start is None:
            continue
        r1, c1 = start[0], start[1]
        r2, c2 = r1, c1
        end = _marker(anchor, "to") if anchor.tag == f"{_XDR}twoCellAnchor" else None
        if end is not None:
            # a shape ending exactly at a cell's top/left edge doesn't reach into that cell
            r2 = max(r1, end[0] if end[2] else end[0] - 1)
            c2 = max(c1, end[1] if end[3] else end[1] - 1)
        texts: list[str] = []
        names: list[str] = []
        _collect(anchor, texts, names)
        if texts:
            out.append(Shape(names[0] if names else "Shape", "\n".join(texts), r1, c1, r2, c2))
    return out


def read_shapes(path: str, book):
    """Attach the shapes in path's drawings to book's sheets."""
    from .xlsx import _sheet_parts

    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        if not any(n.startswith("xl/drawings/") for n in names):
            return
        parts = _sheet_parts(z)
        for sheet in book.sheets:
            part = parts.get(sheet.name)
            if part is None:
                continue
            shapes = []
            for d in _drawing_parts(z, part, names):
                shapes.extend(parse_drawing(z.read(d)))
            if shapes:
                shapes.sort(key=lambda s: (s.r1, s.c1))
                set_shapes(sheet, shapes)
