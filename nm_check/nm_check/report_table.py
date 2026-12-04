"""The printed report table of the largest GSD ratios, read from the workbook's sheet XML (formulas + cached values of
the last save), and its check against the data sheet's ratios (M_GSD_ORAN, column P-My/Mz).

Two layouts are known (measured 2026-12-01 on copies):
  8'7 Tablo 64 on each group sheet: ratio cells =IFERROR(LARGE(<data>!$CK$21:$CK$..,n),"") and name cells
      =INDEX(<data>!$BY:$BY,AGGREGATE(..)) in the same row; rows of an unused page are hidden.
  KA1 2A_KAZIK / 8'8 group sheets: ratio cells =<data>!CX<n> and name cells =<data>!CY<n> (the data sheet's top-15 helper).
The table is found by these formulas (it moves with the Tablo 63 pages), never by a fixed address.
"""
from __future__ import annotations

import re
import zipfile
import xml.etree.ElementTree as ET

M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
TOL = 1e-6


def _col_row(ref: str) -> tuple[str, int]:
    m = re.match(r"([A-Z]+)(\d+)", ref)
    return m.group(1), int(m.group(2))  # pyright: ignore[reportOptionalMemberAccess]  # refs are cell addresses


def _refs(sheet: str) -> str:
    q = "'" + sheet.replace("'", "''") + "'"
    return (re.escape(q) if re.search(r"[^A-Za-z0-9_]", sheet) else "(?:" + re.escape(q) + "|" + re.escape(sheet) + ")")


def read_reports(z: zipfile.ZipFile, sheet_paths: dict, data_sheets: list[str]) -> dict:
    """{data sheet: {'sheet': report sheet, 'rows': [(row, name, value, hidden)]}} for every data sheet that a report
    table reads. Only sheets whose XML holds the marker texts are parsed."""
    pats = {}
    for d in data_sheets:
        r = _refs(d)
        pats[d] = (re.compile(r"LARGE\(" + r + r"!\$CK\$21"), re.compile(r"^" + r + r"!\$?CX\$?\d+$"),
                   re.compile(r + r"!\$BY:\$BY"), re.compile(r"^" + r + r"!\$?CY\$?\d+$"))
    out = {}
    for sh, path in sheet_paths.items():
        if sh in data_sheets or sh.upper().startswith("SABLON"):
            continue
        raw = z.read(path)
        if b"!$CK$21" not in raw and b"!CX" not in raw and b"!$CX" not in raw:
            continue
        shared = {}               # si -> data sheet of a matching master formula (ratio / name)
        rows = {}                 # data sheet -> {row: [name, value, hidden]}
        hidden_rows = set()
        for _ev, el in ET.iterparse(__import__("io").BytesIO(raw), events=("end",)):
            if el.tag == M + "row":
                if el.get("hidden") in ("1", "true"):
                    hidden_rows.add(int(el.get("r")))
                el.clear()
                continue
            if el.tag != M + "c":
                continue
            f = el.find(M + "f")
            if f is None:
                continue
            txt = (f.text or "").strip()
            si = f.get("si")
            hit = None
            if txt:
                for d, (p_large, p_cx, p_by, p_cy) in pats.items():
                    if p_large.search(txt) or p_cx.match(txt):
                        hit = (d, "v"); break
                    if p_by.search(txt) or p_cy.match(txt):
                        hit = (d, "n"); break
                if si is not None and f.get("t") == "shared":
                    shared[si] = hit
            elif si is not None:
                hit = shared.get(si)
            if not hit:
                continue
            d, kind = hit
            _c, r = _col_row(el.get("r"))
            v = el.find(M + "v")
            val = v.text if v is not None else None
            slot = rows.setdefault(d, {}).setdefault(r, [None, None])
            if kind == "v":
                try:
                    slot[1] = float(val) if val not in (None, "") else None
                except ValueError:
                    slot[1] = None
            else:
                slot[0] = val if el.get("t") == "str" else slot[0]
        for d, rr in rows.items():
            lst = [(r, nv[0], nv[1], r in hidden_rows) for r, nv in sorted(rr.items()) if nv[1] is not None or nv[0] is not None]
            if lst:
                out.setdefault(d, {"sheet": sh, "rows": lst})
    return out


def check(report: dict, ratios: dict) -> dict:
    """Printed rows against the data sheet's P-My/Mz ratios sorted largest first (ties in sheet order).
    Returns {'state': 'ok'|'bad'|'none', 'sheet', 'printed', 'calculated', 'equal', 'bad': [...], 'note'}."""
    if not report or not report.get("rows"):
        return {"state": "none", "note": "rapor tablosu bulunamadı"}
    exp = sorted(((v[2], k, n) for k, (n, v) in enumerate(ratios.items()) if v and v[2] is not None),
                 key=lambda t: (-t[0], t[1]))
    rows = [r for r in report["rows"] if r[2] is not None]
    printed = [r for r in rows if not r[3]]
    bad = []
    for k, (row, name, val, hid) in enumerate(rows):
        if k >= len(exp):
            bad.append({"row": row, "name": name, "value": val, "exp_name": None, "exp_value": None})
            continue
        ev, _i, en = exp[k]
        same_v = abs(val - ev) <= TOL * max(1.0, abs(ev))
        tie = sum(1 for t in exp if abs(t[0] - ev) <= TOL * max(1.0, abs(ev))) > 1
        same_n = name is None or name.strip() == en or tie
        if not (same_v and same_n):
            bad.append({"row": row, "name": name, "value": val, "exp_name": en, "exp_value": ev})
    n_print = len(printed)
    note = f"{report['sheet']}: {n_print} satır basılı" + (f", {len(rows) - n_print} satır gizli sayfada" if len(rows) > n_print else "")
    return {"state": "bad" if bad else "ok", "sheet": report["sheet"], "printed": n_print, "calculated": len(rows),
            "equal": len(rows) - len(bad), "bad": bad[:20], "note": note,
            "top_printed": printed[0][2] if printed else None, "top_gsd": exp[0][0] if exp else None}
