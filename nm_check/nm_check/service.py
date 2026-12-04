"""Service stresses of the Servis 1 loads (owner D10-D14, 2026-12-04) and the AASHTO 2020 5.6.7 crack-control terms.

Section: the strength section's outline, holes and bars, cracked elastic: concrete linear in compression with Ec from
GSD Property, no tension; steel elastic Es. One strain plane per load from structuralcodes calculate_strain_profile.
Gross-section tension (the 5.6.7 trigger): the same outline, concrete linear in tension and compression, no bars.

5.6.7 geometry in the load's own direction (D13): the strain gradient of the cracked solve points to the tension side;
tension face = the outline point furthest that way, h = depth of the outline along it, dc = tension face to the most
strained bar centre along it, s = that bar to its neighbours in the outer bar layer (the larger of the two nearest).
The limit s <= 123000 γe / (βs fss) - 2 dc needs γe, which the window applies (typed there), so here only its terms.

Units inside: N, mm, MPa. Load units kN, kNm. Compression negative in the library (n = -Pu).
"""
from __future__ import annotations

import math
import re
import warnings

import numpy as np
from shapely.geometry import Point, Polygon
from structuralcodes.geometry import SurfaceGeometry, add_reinforcement
from structuralcodes.materials.basic import GenericMaterial
from structuralcodes.materials.constitutive_laws import UserDefined
from structuralcodes.sections import BeamSection

from .section import FAST, BuiltSection, FastMarinIntegrator

SERVICE_RE = re.compile(r"^Servis[\s-]*1(?!\d)", re.I)    # 'Servis 1(max)_P1_J' (8'7), 'Servis-1' (KA1)
FR_K = 0.24 * math.sqrt(6.894757)     # AASHTO 2020 5.4.2.6: fr = 0.24 λ √f'c (ksi) = 0.630 √f'c (MPa), λ = 1
TRIGGER = 0.8                         # 5.6.7 applies where gross-section tension > 0.8 fr
FSS_LIMIT = 0.6                       # fss <= 0.6 fy
EPS_R = 0.01                          # strain range of the elastic laws (flag 2 keeps the slope beyond it)
MAX_ITER = 50


def _section(bs: BuiltSection, Ec: float, cracked: bool) -> BeamSection:
    top = 0.0 if cracked else Ec * EPS_R
    conc = GenericMaterial(density=2500, name="Elastik beton",
                           constitutive_law=UserDefined([-EPS_R, 0.0, EPS_R], [-Ec * EPS_R, 0.0, top], flag=2,
                                                        eps_u=(-EPS_R, EPS_R)))
    geom = SurfaceGeometry(Polygon(bs.outline, bs.holes), conc, concrete=True)
    if cracked:     # net steel: the bar area is also inside the concrete surface, so concrete is taken off in compression
        steel = GenericMaterial(density=7850, name="Elastik çelik (net)",
                                constitutive_law=UserDefined([-EPS_R, 0.0, EPS_R],
                                                             [-(bs.Es - Ec) * EPS_R, 0.0, bs.Es * EPS_R], flag=2,
                                                             eps_u=(-EPS_R, EPS_R)))
        for y, z in bs.bars:
            geom = add_reinforcement(geom, (y, z), bs.dbar, steel)
    sec = BeamSection(geom)
    if FAST:
        sec.section_calculator.integrator = FastMarinIntegrator()
    return sec


def _outer_layer(bs: BuiltSection) -> np.ndarray:
    """Indices of the bars of the outer layer: those nearest the outer outline (within half a bar diameter)."""
    ring = Polygon(bs.outline).exterior
    d = np.array([ring.distance(Point(b)) for b in bs.bars])
    return np.flatnonzero(d <= d.min() + 0.5 * bs.dbar)


def _spacing(bars: np.ndarray, i: int, layer: np.ndarray) -> float | None:
    """Centre spacing of bar i to its neighbours in the outer layer: the nearest bar, and the nearest bar on another
    side of it (direction more than 60 deg from the first: the other way along a ring or row, or along the other face
    at a corner); the larger of the two. At the end of an open row there is no second one: the nearest only."""
    others = np.array([j for j in layer if j != i] or [j for j in range(len(bars)) if j != i], dtype=int)
    if not len(others):
        return None
    v = bars[others] - bars[i]
    d = np.hypot(v[:, 0], v[:, 1])
    k = int(np.argmin(d))
    u = v[k] / d[k]
    cos = (v @ u) / np.where(d > 0, d, 1.0)
    side = (cos < math.cos(math.radians(60))) & (d > 0)
    return float(max(d[k], d[side].min())) if side.any() else float(d[k])


def check(bs: BuiltSection, prop: dict, loads: list) -> dict:
    """loads: the data sheet rows (name, Pu, My, Mz, Vy, Vz, T). Returns {'rows': [...], 'Ec', 'Es', 'n', 'fr', ...}."""
    out = {"Ec": None, "Es": bs.Es, "fy": bs.fy, "fc": bs.fc, "rows": [], "notes": []}
    svc = [L for L in loads if SERVICE_RE.match(L[0] or "")]
    if not svc:
        out["notes"].append("Servis 1 yükü yok")
        return out
    if not prop.get("Ec"):
        out["notes"].append("GSD Property'de Ec yok: servis gerilmeleri hesaplanmadı")
        return out
    Ec = prop["Ec"] / 1000.0
    fr = FR_K * math.sqrt(bs.fc)
    out.update({"Ec": Ec, "n": bs.Es / Ec, "fr": fr, "trigger": TRIGGER, "fss_limit": FSS_LIMIT * bs.fy})
    cr, gr = _section(bs, Ec, True).section_calculator, _section(bs, Ec, False).section_calculator
    P = np.asarray(bs.outline + [p for h in bs.holes for p in h], dtype=float)     # concrete points (corners)
    O = np.asarray(bs.outline, dtype=float)
    B = np.asarray(bs.bars, dtype=float)
    layer = _outer_layer(bs)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        for name, pu, my, mz, *_ in svc:
            row = {"name": name, "Pu": pu, "My": my, "Mz": mz}
            n, m_y, m_z = -pu * 1e3, my * 1e6, mz * 1e6
            g = gr.calculate_strain_profile(n=n, my=m_y, mz=m_z, max_iter=MAX_ITER)
            if not g.converged:
                row["error"] = "brüt kesit çözülemedi"
                out["rows"].append(row)
                continue
            eg = g.eps_a - g.chi_z * P[:, 0] + g.chi_y * P[:, 1]
            row["ft_gross"] = float(eg.max() * Ec)              # + tension
            row["trig"] = row["ft_gross"] / (TRIGGER * fr)
            r =cr.calculate_strain_profile(n=n, my=m_y, mz=m_z, max_iter=MAX_ITER)
            if not r.converged:
                row["error"] = "çatlamış kesit çözülemedi"
                out["rows"].append(row)
                continue
            ec = r.eps_a - r.chi_z * P[:, 0] + r.chi_y * P[:, 1]
            eb = r.eps_a - r.chi_z * B[:, 0] + r.chi_y * B[:, 1]
            row["sc"] = float(min(ec.min(), 0.0) * Ec)          # largest concrete compression (negative)
            row["fss"] = float(max(eb.max(), 0.0) * bs.Es)       # largest steel tension
            row["fss_ratio"] = row["fss"] / (FSS_LIMIT * bs.fy)
            grad = np.array([-r.chi_z, r.chi_y])                 # strain grows along this (y, z) direction
            gn = float(np.hypot(*grad))
            if gn > 0 and row["fss"] > 0:
                u = grad / gn
                po, pb = O @ u, B @ u
                ib = int(np.argmax(eb))
                h = float(po.max() - po.min())
                dc = float(po.max() - pb[ib])
                row.update({"dc": dc, "h": h, "beta_s": 1.0 + dc / (0.7 * (h - dc)), "s": _spacing(B, ib, layer),
                            "bar": [float(B[ib, 0]), float(B[ib, 1])], "dir": math.degrees(math.atan2(u[1], u[0]))})
            out["rows"].append(row)
    return out


def summary(svc: dict) -> dict:
    """Values that do not depend on γe (the tile and the all-groups page add the γe-dependent pass / fail)."""
    rows = [r for r in svc.get("rows") or [] if "fss" in r]
    if not rows:
        return {}
    top = max(rows, key=lambda r: r["fss"])
    return {"svc_count": len(svc["rows"]), "svc_fss_max": top["fss"], "svc_fss_max_name": top["name"],
            "svc_sc_min": min(r["sc"] for r in rows),
            "svc_needed": sum(1 for r in rows if (r.get("trig") or 0) > 1),
            "svc_failed_solve": sum(1 for r in svc["rows"] if "error" in r)}


def s_limit(row: dict, gamma_e: float) -> float | None:
    """AASHTO 2020 5.6.7-1 in SI: s <= 123000 γe / (βs fss) - 2 dc (mm, MPa)."""
    if not row.get("fss") or row.get("beta_s") is None:
        return None
    return 123000.0 * gamma_e / (row["beta_s"] * row["fss"]) - 2.0 * row["dc"]


def verdict(row: dict, gamma_e: float, fss_limit: float) -> tuple[str, float | None]:
    """('yok' | 'hata' | 'gerekmez' | 'saglar' | 'fss' | 's', s limit). Same rule as the window's JS."""
    if "error" in row:
        return "hata", None
    if row["trig"] <= 1:
        return "gerekmez", None
    if row["fss"] > fss_limit:
        return "fss", s_limit(row, gamma_e)
    sl = s_limit(row, gamma_e)
    if sl is None:
        return "saglar", None                    # no steel in tension: nothing to space
    return ("saglar" if row.get("s") is not None and row["s"] <= sl else "s"), sl
