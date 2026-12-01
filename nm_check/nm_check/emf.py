"""Read a GSD section picture (EMF) into outline polygons, holes and bar circles.

GSD draws the section as filled polygons and every bar as an ellipse. The fill colour (brush) tells
them apart (measured 2026-12-01 on the 8'7 / KA1 data sheets): section #d5ffff, hole #ffffff,
bar #000080. Coordinates are logical units of the picture; scaling is done by the caller.
"""
from __future__ import annotations

import struct
from dataclasses import dataclass, field

EMR_HEADER = 1
EMR_POLYGON = 3
EMR_POLYPOLYGON = 8
EMR_SELECTOBJECT = 37
EMR_CREATEBRUSHINDIRECT = 39
EMR_DELETEOBJECT = 40
EMR_ELLIPSE = 42
EMR_POLYGON16 = 86
EMR_POLYPOLYGON16 = 91


def _hex(colorref: int) -> str:
    r, g, b = colorref & 0xFF, (colorref >> 8) & 0xFF, (colorref >> 16) & 0xFF
    return f"#{r:02x}{g:02x}{b:02x}"


@dataclass
class Shape:
    points: list            # [(x, y)] for a polygon
    brush: str | None       # fill colour '#rrggbb' or None


@dataclass
class EmfSection:
    polygons: list = field(default_factory=list)    # [Shape]
    ellipses: list = field(default_factory=list)    # [(cx, cy, w, h, brush)]


def read_emf(data: bytes) -> EmfSection:
    out = EmfSection()
    brushes: dict[int, str] = {}
    cur: str | None = None
    i = 0
    while i + 8 <= len(data):
        t, n = struct.unpack_from("<II", data, i)
        if n < 8 or i + n > len(data):
            break
        if t == EMR_CREATEBRUSHINDIRECT:
            ih, _style, color = struct.unpack_from("<III", data, i + 8)
            brushes[ih] = _hex(color)
        elif t == EMR_SELECTOBJECT:
            ih = struct.unpack_from("<I", data, i + 8)[0]
            if ih in brushes:
                cur = brushes[ih]
            elif ih & 0x80000000:
                # stock objects: WHITE_BRUSH 0, LTGRAY 1, GRAY 2, DKGRAY 3, BLACK 4, NULL 5
                stock = ih & 0x7FFFFFFF
                if stock <= 5:
                    cur = {0: "#ffffff", 1: "#c0c0c0", 2: "#808080", 3: "#404040", 4: "#000000", 5: None}[stock]
        elif t == EMR_DELETEOBJECT:
            brushes.pop(struct.unpack_from("<I", data, i + 8)[0], None)
        elif t == EMR_ELLIPSE:
            l, tp, r, b = struct.unpack_from("<4i", data, i + 8)
            out.ellipses.append(((l + r) / 2, (tp + b) / 2, abs(r - l), abs(b - tp), cur))
        elif t in (EMR_POLYGON16, EMR_POLYGON):
            c = struct.unpack_from("<I", data, i + 24)[0]
            fmt, step = ("<2h", 4) if t == EMR_POLYGON16 else ("<2i", 8)
            pts = [struct.unpack_from(fmt, data, i + 28 + step * k) for k in range(c)]
            out.polygons.append(Shape(pts, cur))
        elif t in (EMR_POLYPOLYGON16, EMR_POLYPOLYGON):
            npol = struct.unpack_from("<I", data, i + 24)[0]
            counts = struct.unpack_from(f"<{npol}I", data, i + 32)
            off = i + 32 + 4 * npol
            fmt, step = ("<2h", 4) if t == EMR_POLYPOLYGON16 else ("<2i", 8)
            for c in counts:
                out.polygons.append(Shape([struct.unpack_from(fmt, data, off + step * k) for k in range(c)], cur))
                off += step * c
        i += n
    return out
