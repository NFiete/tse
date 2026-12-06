"""Text boxes and other shapes read from a file's drawings, shown read-only.

openpyxl doesn't load shapes, so `io/drawings.py` reads them straight from the zip. They are
anchored to cells and follow inserted/deleted rows and columns, but tse never writes them back.
"""
from __future__ import annotations

from dataclasses import dataclass, replace


@dataclass(frozen=True)
class Shape:
    name: str
    text: str
    r1: int  # 1-based anchor cell (top-left) ...
    c1: int
    r2: int  # ... and the cell the shape ends in
    c2: int


def set_shapes(sheet, shapes):
    sheet.shapes = list(shapes)
    idx: dict[tuple, list] = {}
    for s in sheet.shapes:
        idx.setdefault((s.r1, s.c1), []).append(s)
    sheet.shape_anchors = idx


def at(sheet, r: int, c: int) -> list:
    return sheet.shape_anchors.get((r, c), [])


def shift(sheet, axis: str, idx: int, n: int):
    """Move shapes for n rows/cols inserted (n > 0) or deleted (n < 0) at idx."""
    if not sheet.shapes:
        return
    from .structure import _shift_fn

    f = _shift_fn(axis, idx, n)
    out = []
    for s in sheet.shapes:
        lo, hi = (s.r1, s.r2) if axis == "row" else (s.c1, s.c2)
        res = f(lo, hi)
        if res is None:  # its cells were all deleted: Excel keeps the shape, squashed at the cut
            res = (idx, idx)
        if axis == "row":
            out.append(replace(s, r1=res[0], r2=res[1]))
        else:
            out.append(replace(s, c1=res[0], c2=res[1]))
    set_shapes(sheet, out)
