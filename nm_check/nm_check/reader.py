"""Read the GSD results of the data sheets of a Bridge workbook (8'7 pier groups, 8'8 foundation groups,
KA1 abutment piles) and, when found, the GSD export file named in the sheet's stamp.

Nothing is written. The workbook is copied to a temporary folder first (it may be open in Excel), and only the
data sheets and the group table are read (never INPUT!T3). Areas are found by the sheet-level names that
GSD_OKU and MIDAS_AYAK / MIDAS_KAZIK create (docs/global-input/nm-check-plan.md section 2).
"""
from __future__ import annotations

import os
import posixpath
import re
import shutil
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Any, cast

import openpyxl
from openpyxl.utils import column_index_from_string, range_boundaries

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

PROP_LABELS = {
    "Compressive strength, fck": "fck",
    "Modulus of elasticity, Ec": "Ec",
    "Yield strength, fy": "fy",
    "Modulus of elasticity, Es": "Es",
    "Rebar area, As": "As",
    "Area": "Area",
    "Ixx": "Ixx",
    "Iyy": "Iyy",
    "Izz": "Izz",
    "Centroid (y)": "cy",
    "Centroid (z)": "cz",
}


@dataclass
class GroupData:
    book: str                      # workbook path as given
    sheet: str                     # data sheet name
    group_no: int | None
    group_name: str
    section_type: str              # from the group table ('' when none)
    stamp: str                     # M_GSD_DAMGA text ('' = no GSD read)
    prop: dict = field(default_factory=dict)        # SI units: kN/m2, m2, m4, m
    concrete_law: str = ""
    pm: list = field(default_factory=list)          # GSD design curve at angle 0: [(Pu kN, Mu kNm)]
    ratios: dict = field(default_factory=dict)      # name -> (P-My, P-Mz, P-My/Mz)
    loads: list = field(default_factory=list)       # [(name, Pu, My, Mz, Vy, Vz, T)]
    emf: bytes | None = None                        # section picture
    notes: list = field(default_factory=list)
    force_stamps: list = field(default_factory=list)   # [(label, text)] MIDAS force reads (M_TESIR_STATIK / _DEPREM / per pier)
    report: dict = field(default_factory=dict)          # printed report table (report_table.read_report fills it)

    @property
    def has_gsd(self) -> bool:
        return bool(self.stamp.strip()) and bool(self.pm) and self.emf is not None


@dataclass
class ExportData:
    path: str
    prop: dict = field(default_factory=dict)
    concrete_law: str = ""
    detail: dict = field(default_factory=dict)      # neutral-axis angle -> [(Pu, My, Mz, eps_st, phi)] (regular curves)
    blocks: list = field(default_factory=list)      # every 'P-M detail' block in order: [(angle, rows)] (incl. per-load)
    ratios: dict = field(default_factory=dict)
    loads: list = field(default_factory=list)       # [(name, Pu, My, Mz, Vy, Vz, T)]
    emf: bytes | None = None
    mtime: float | None = None                      # file time of the export (os.path.getmtime)


# ---------------------------------------------------------------------------- helpers

def _copy(path: str) -> tuple[str, str]:
    d = tempfile.mkdtemp(prefix="nmcheck_")
    dst = os.path.join(d, "book" + os.path.splitext(path)[1].lower())
    shutil.copy2(path, dst)
    return d, dst


def _rels(z: zipfile.ZipFile, path: str) -> dict:
    d, b = posixpath.split(path)
    rp = f"{d}/_rels/{b}.rels"
    if rp not in z.namelist():
        return {}
    out = {}
    for e in ET.fromstring(z.read(rp)).findall("pr:Relationship", NS):
        if e.get("TargetMode") == "External":
            continue
        out[e.get("Id")] = posixpath.normpath(posixpath.join(d, cast(str, e.get("Target"))))
    return out


def _sheet_paths(z: zipfile.ZipFile) -> list[tuple[str, str]]:
    wbx = ET.fromstring(z.read("xl/workbook.xml"))
    r = _rels(z, "xl/workbook.xml")
    return [(cast(str, s.get("name")), r[s.get(RID + "id")]) for s in cast(ET.Element, wbx.find("m:sheets", NS))]


def _defined_names(z: zipfile.ZipFile) -> tuple[dict, dict]:
    """(workbook-level {name: ref}, sheet-level {sheet name: {name: ref}})"""
    wbx = ET.fromstring(z.read("xl/workbook.xml"))
    sheets = [s.get("name") for s in cast(ET.Element, wbx.find("m:sheets", NS))]
    glob, local = {}, {}
    dn = wbx.find("m:definedNames", NS)
    if dn is None:
        return glob, local
    for e in dn:
        name, ref, lid = e.get("name"), (e.text or "").strip(), e.get("localSheetId")
        if lid is None:
            glob[name] = ref
        else:
            local.setdefault(sheets[int(lid)], {})[name] = ref
    return glob, local


def _split_ref(ref: str) -> tuple[str, str]:
    m = re.match(r"^'?(.*?)'?!(.+)$", ref)
    if not m:
        raise ValueError(f"not a range: {ref}")
    return m.group(1).replace("''", "'"), m.group(2).replace("$", "")


def _section_picture(z: zipfile.ZipFile, sheet_path: str) -> bytes | None:
    sx = ET.fromstring(z.read(sheet_path))
    dr = sx.find("m:drawing", NS)
    if dr is None:
        return None
    dpath = _rels(z, sheet_path)[dr.get(RID + "id")]
    drr = _rels(z, dpath)
    cands = []
    for anc in ET.fromstring(z.read(dpath)):
        fr = anc.find("xdr:from", NS)
        if fr is None:
            continue
        row, col = int(cast(Any, fr.find("xdr:row", NS)).text) + 1, int(cast(Any, fr.find("xdr:col", NS)).text) + 1
        for pic in anc.iter("{%s}pic" % NS["xdr"]):
            nv = pic.find("xdr:nvPicPr/xdr:cNvPr", NS)
            bl = pic.find(".//a:blip", NS)
            media = drr.get(bl.get(RID + "embed")) if bl is not None else None
            if media and media.lower().endswith(".emf"):
                cands.append(((cast(Any, nv).get("name") or "").upper(), row, col, media))
    named = [c for c in cands if "GSD_KESIT" in c[0]]
    if not named:
        named = [c for c in cands if c[1] <= 60 and c[2] <= 24]
    return z.read(named[0][3]) if named else None


def _num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


# ---------------------------------------------------------------------------- property block

def parse_property(rows: dict, r0: int, r1: int, c0: int, c1: int) -> tuple[dict, str, list]:
    """rows: {row: {col: value}}. Labels in the 3rd / 7th column of the block, value in the 16th
    (data sheet A1:X60 and export 'Property' share this layout). Returns (prop SI, concrete law, notes)."""
    prop, law, notes = {}, "", []
    lab_cols, val_col = (c0 + 2, c0 + 6), c0 + 15
    for r in range(r0, r1 + 1):
        row = rows.get(r, {})
        lab = next((row.get(c) for c in (lab_cols[1], lab_cols[0]) if isinstance(row.get(c), str)), None)
        if not lab:
            continue
        lab = lab.strip()
        if lab == "Nonlinear property" and not law and isinstance(row.get(val_col), str):
            law = row[val_col].strip()
        key = PROP_LABELS.get(lab)
        v = _num(row.get(val_col))
        if key and v is not None and key not in prop:
            prop[key] = v
        if lab.startswith("3. Design Load"):
            break
    return prop, law, notes


# ---------------------------------------------------------------------------- workbook

def read_workbook(path: str, groups: list[int] | None = None) -> list[GroupData]:
    """Every data sheet of the workbook (or the picked group numbers)."""
    tmpdir, copy = _copy(path)
    try:
        z = zipfile.ZipFile(copy)
        glob, local = _defined_names(z)
        sheet_paths = dict(_sheet_paths(z))
        data_sheets = [s for s, names in local.items()
                       if "M_GSD_OZELLIK" in names and not s.upper().startswith("SABLON")]
        wb = openpyxl.load_workbook(copy, read_only=True, data_only=True)
        try:
            from .report_table import read_reports
            reports: dict[str, Any] = read_reports(z, sheet_paths, data_sheets)
        except Exception as e:      # the check is optional: the rest still works
            reports = {"__error__": f"{type(e).__name__}: {e}"}

        # group table (8'7 OA_GRUP_TABLO, 8'8 T_GRUP_TABLO): number, name, section type
        gtab = {}
        for nm in ("OA_GRUP_TABLO", "T_GRUP_TABLO"):
            if nm in glob:
                sh, rng = _split_ref(glob[nm])  # pyright: ignore[reportAssignmentType]  # rng is reused below as the local def rng; here a str
                c0, r0, c1, r1 = range_boundaries(rng)  # pyright: ignore[reportArgumentType]  # rng is the str from the line above
                for row in cast(Any, wb[sh].iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1, values_only=True)):
                    if row and _num(row[0]) is not None:
                        gtab[int(row[0])] = (str(row[1] or ""), str(row[2] or "") if len(row) > 2 else "")
                break

        out = []
        for s in data_sheets:
            names = local[s]
            ws = wb[s]

            def rng(nm, default) -> Any:
                ref = names.get(nm)
                return range_boundaries(_split_ref(ref)[1]) if ref else range_boundaries(default)

            areas = {
                "prop": rng("M_GSD_OZELLIK", "A1:X60"),
                "pm": rng("M_GSD_PM", "Z1:AW33"),
                "oran": rng("M_GSD_ORAN", "BX1:CU3839"),
                "tesir": rng("M_TESIR_BLOK", "CW26:DE3839"),
                "damga": rng("M_GSD_DAMGA", "DG5"),
            }
            stamp_areas = [(lab, rng(nm, "DG2")) for nm, lab in (("M_TESIR_STATIK", "statik"), ("M_TESIR_DEPREM", "deprem"),
                                                                  ("M_TESIR_AYAK_DAMGA", "ayak")) if names.get(nm)]
            for _lab, a in stamp_areas:
                areas["st_" + _lab] = a
            # M_TESIR_NO is a constant (=3) on the data sheets; a cell reference is also accepted
            no_ref = (names.get("M_TESIR_NO") or "").lstrip("=").strip()
            no_const = _num(float(no_ref)) if re.fullmatch(r"-?\d+(\.\d+)?", no_ref) else None
            areas["no"] = rng("M_TESIR_NO", "DG1") if (no_ref and no_const is None) else None
            max_row = max(a[3] for a in areas.values() if a)
            max_col = max(a[2] for a in areas.values() if a)
            rows: dict[int, dict] = {}
            for r_i, row in enumerate(ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col, values_only=True), 1):
                vals = {c: v for c, v in enumerate(row, 1) if v is not None and v != ""}
                if vals:
                    rows[r_i] = vals
            cell = cast(Any, lambda r, c: rows.get(r, {}).get(c))

            gno = int(no_const) if no_const is not None else None
            if areas["no"]:
                gno = _num(cell(areas["no"][1], areas["no"][0]))
                gno = int(gno) if gno is not None else None
            gname, gtype = gtab.get(gno, ("", "")) if gno is not None else ("", "")
            if not gname:
                gname = ("Kenar ayak kazıkları" if s.upper() == "MIDAS_CIKTISI_KAZIK"
                         else s[len("MIDAS_"):] if s.upper().startswith("MIDAS_") else s)
            stamp = cell(areas["damga"][1], areas["damga"][0])
            g = GroupData(book=path, sheet=s, group_no=gno, group_name=gname, section_type=gtype,
                          stamp=str(stamp or ""))

            c0, r0, c1, r1 = areas["prop"]
            g.prop, g.concrete_law, _ = parse_property(rows, r0, r1, c0, c1)

            # GSD design curve: the 'Pu' header and the 'Mn' / 'M' header beside it
            c0, r0, c1, r1 = areas["pm"]
            hdr = next(((r, c) for r in range(r0, r1 + 1) for c in range(c0, c1 + 1)
                        if isinstance(cell(r, c), str) and cell(r, c).strip().startswith("Pu")), None)
            if hdr:
                hr, pc = hdr
                mc = next((c for c in range(pc + 1, c1 + 1) if isinstance(cell(hr, c), str) and cell(hr, c).strip().startswith("M")), None)
                for r in range(hr + 1, r1 + 1):
                    p, m = _num(cell(r, pc)), _num(cell(r, mc)) if mc else None
                    if p is None or m is None:
                        break
                    g.pm.append((p, m))

            # ratio table: header row with 'Load Comb', the next row names P-My / P-Mz / P-My/Mz
            c0, r0, c1, r1 = areas["oran"]
            hr = next((r for r in range(r0, min(r1, r0 + 40) + 1) for c in range(c0, c1 + 1)
                       if isinstance(cell(r, c), str) and cell(r, c).strip().startswith("Load Comb")), None)
            if hr:
                ncol = next(c for c in range(c0, c1 + 1) if isinstance(cell(hr, c), str) and cell(hr, c).strip().startswith("Load Comb"))
                sub = {str(cell(hr + 1, c)).strip(): c for c in range(c0, c1 + 1) if isinstance(cell(hr + 1, c), str)}
                cy_, cz_, cyz = sub.get("P-My"), sub.get("P-Mz"), sub.get("P-My/Mz")
                for r in range(hr + 2, r1 + 1):
                    nm = cell(r, ncol)
                    if not isinstance(nm, str):
                        if r > hr + 2 and cell(r + 1, ncol) is None:
                            break
                        continue
                    g.ratios[nm.strip()] = tuple(_num(cell(r, c)) if c else None for c in (cy_, cz_, cyz))

            # loads: No, No, name, Pu, My, Mz, Vy, Vz, T from the block's first column
            c0, r0, c1, r1 = areas["tesir"]
            for r in range(r0, r1 + 1):
                nm = cell(r, c0 + 2)
                if not isinstance(nm, str) or not nm.strip():
                    if cell(r + 1, c0 + 2) is None:
                        break
                    continue
                v = [_num(cell(r, c0 + 3 + k)) for k in range(6)]
                if v[0] is None:
                    continue
                g.loads.append((nm.strip(), *[x if x is not None else 0.0 for x in v]))

            for lab, (sc0, sr0, sc1, sr1) in stamp_areas:
                if lab == "ayak":      # pier | static stamp | seismic stamp
                    for r in range(sr0, sr1 + 1):
                        pier = cell(r, sc0)
                        for k, kind in ((1, "statik"), (2, "deprem")):
                            t = cell(r, sc0 + k) if sc0 + k <= sc1 else None
                            if isinstance(t, str) and re.search(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}", t):
                                g.force_stamps.append((f"{kind} {pier}", t.strip()))
                else:
                    t = cell(sr0, sc0)
                    if isinstance(t, str) and t.strip():
                        g.force_stamps.append((lab, t.strip()))

            g.report = reports.get(s) or ({"error": reports["__error__"]} if "__error__" in reports else {})
            g.emf = _section_picture(z, sheet_paths[s])
            if not g.stamp.strip():
                g.notes.append("GSD okuması yok (damga boş)")
            out.append(g)
        wb.close()
        z.close()
        if groups:
            out = [g for g in out if g.group_no in groups]
        return sorted(out, key=lambda g: (g.group_no is None, g.group_no or 0, g.sheet))
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


# ---------------------------------------------------------------------------- GSD export

def stamp_file_name(stamp: str) -> str | None:
    m = re.search(r"([^\\/:*?\"<>|]+?\.xlsx)", stamp or "", re.I)
    return m.group(1).strip() if m else None


def find_export(stamp: str, folders: list[str]) -> str | None:
    name = stamp_file_name(stamp)
    if not name:
        return None
    key = name.replace(" ", "").lower()
    for f in folders:
        if not f or not os.path.isdir(f):
            continue
        for root, _dirs, files in os.walk(f):
            for fn in files:
                if fn.replace(" ", "").lower() == key:
                    return os.path.join(root, fn)
    return None


def read_export(path: str) -> ExportData:
    tmpdir, copy = _copy(path)
    try:
        wb = openpyxl.load_workbook(copy, read_only=True, data_only=True)
        e = ExportData(path=path, mtime=os.path.getmtime(path))
        ws = wb["Property"]
        rows = {}
        for r_i, row in enumerate(ws.iter_rows(min_row=1, max_row=12000, max_col=24, values_only=True), 1):
            vals = {c: v for c, v in enumerate(row, 1) if v is not None and v != ""}
            if vals:
                rows[r_i] = vals
        e.prop, e.concrete_law, _ = parse_property(rows, 1, 200, 1, 24)
        # design loads: one row per load (No, Name, Pu, My, Mz, Vy, Vz, T) or two (Pu My Mz / Vy Vz T)
        hdr = next((r for r, v in rows.items() if any(isinstance(x, str) and x.startswith("Pu(") for x in v.values())), None)
        if hdr:
            cols = {str(v).split("(")[0]: c for c, v in rows[hdr].items() if isinstance(v, str)}
            two = not any(k in cols for k in ("Vy", "Vz"))
            ncol = cols.get("Name")
            r = hdr + (2 if two else 1)
            while r in rows or r + 1 in rows:
                row = rows.get(r, {})
                nm = row.get(ncol)
                if isinstance(nm, str):
                    if two:
                        nx = rows.get(r + 1, {})
                        vals = [row.get(cols["Pu"]), row.get(cols["My"]), row.get(cols["Mz"]),
                                nx.get(cols["Pu"]), nx.get(cols["My"]), nx.get(cols["Mz"])]
                        r += 2
                    else:
                        vals = [row.get(cols.get(k)) for k in ("Pu", "My", "Mz", "Vy", "Vz", "T")]
                        r += 1
                    e.loads.append((nm.strip(), *[_num(x) or 0.0 for x in vals]))
                else:
                    r += 1
        # P-M detail: blocks 'Neutral axis rotation angle = a', then No, Pu, My, Mz, eps_st, redu. factor
        if "P-M detail" in wb.sheetnames:
            ang, cols = None, None
            for row in wb["P-M detail"].iter_rows(values_only=True):
                row = list(row)
                if any(isinstance(x, str) and x.startswith("Neutral axis rotation angle") for x in row if x):
                    a = next(_num(x) for x in row if _num(x) is not None)
                    # GSD writes its regular curves (0-360 deg in 15 deg steps) first, then one curve per load at
                    # irregular angles; e.detail keeps the first block of an angle (the regular one), e.blocks every
                    # block in order (the per-load curves for the picked-load view).
                    e.blocks.append((a, []))
                    if a in e.detail:
                        ang = "dup"
                        cols = None
                        continue
                    ang = a
                    e.detail[ang] = []
                    cols = None
                    continue
                if ang is None:
                    continue
                if cols is None and any(isinstance(x, str) and x.startswith("Pu") for x in row if x):
                    cols = {str(x).split("(")[0].strip(): k for k, x in enumerate(row) if isinstance(x, str)}
                    continue
                if cols and _num(row[cols["No"]]) is not None:
                    get = lambda k: _num(row[cols[k]]) if k in cols else None  # pyright: ignore[reportOptionalSubscript]  # cols is a dict here (checked on the line above)
                    rec = (get("Pu"), get("My"), get("Mz"), get("εst"), get("redu. factor"))
                    e.blocks[-1][1].append(rec)
                    if ang != "dup":
                        e.detail[ang].append(rec)
        # ratios
        if "P-My-Mz Curve" in wb.sheetnames:
            hr_seen = False
            for row in wb["P-My-Mz Curve"].iter_rows(values_only=True):
                v = [x for x in row if x is not None]
                if not hr_seen:
                    hr_seen = any(isinstance(x, str) and x.startswith("P-My") for x in v)
                    continue
                if v and isinstance(v[0], str) and len(v) >= 4:
                    e.ratios[v[0].strip()] = tuple(_num(x) for x in v[1:4])
        wb.close()
        with zipfile.ZipFile(copy) as z:
            media = sorted(n for n in z.namelist() if n.startswith("xl/media/") and n.lower().endswith(".emf"))
            # the section picture is the first EMF that holds ellipses (bars)
            from .emf import read_emf
            for m in media:
                d = z.read(m)
                if read_emf(d).ellipses:
                    e.emf = d
                    break
        return e
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
