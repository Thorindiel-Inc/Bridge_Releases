"""Comparisons with GSD: P-M curve (item 2) and the ratio of every design load (item 4).

Signs: kN and kNm outside, compression positive (GSD); the library works in N / Nmm with compression
negative. phi: AASHTO 5.5.4.2 from the net tensile strain of the extreme bar,
phi = 0.75 + 0.15 (et - ecl) / (etl - ecl), 0.75 <= phi <= 0.90, ecl = fy / Es, etl = 0.005.
GSD's ratio is the radial distance from the origin to its P-My-Mz surface (measured 2026-12-01 on P25),
so the library ratio is formed the same way against the phi-reduced library surface (convex hull).
"""
from __future__ import annotations

import hashlib
import json
import math
import os

import numpy as np
from scipy.spatial import ConvexHull

from .section import BuiltSection

ETL = 0.005
TOL_N = 1e3          # bisection tolerance in N (the library default 0.01 N does not converge at 1e8 N)


def phi_aashto(et: float, fy: float, Es: float) -> float:
    ecl = fy / Es
    return float(min(0.9, max(0.75, 0.75 + 0.15 * (et - ecl) / (ETL - ecl))))


def extreme_tension(bs: BuiltSection, eps_a: float, chi_y: float, chi_z: float) -> float:
    """Largest bar strain (tension +) of a strain plane eps = eps_a - chi_z * y + chi_y * z."""
    B = np.asarray(bs.bars)
    return float((eps_a - chi_z * B[:, 0] + chi_y * B[:, 1]).max())


def strength(bs: BuiltSection, theta: float, p_kn: float):
    """Nominal bending strength at axial load p (kN, compression +) for neutral-axis angle theta (rad).
    Returns (M kNm, m_y, m_z, phi, net tensile strain of the extreme bar) or None outside the axial range.
    Kept in bs.memo (filled from and saved to the strength cache file of the section): a call gives the same
    numbers whatever came before it (measured 2026-12-04 at 90 deg: no drift of the stored bar data)."""
    k = (float(theta), float(p_kn))
    if k in bs.memo:
        return bs.memo[k]
    try:
        r = bs.sec.section_calculator.calculate_bending_strength(theta=theta, n=-p_kn * 1e3, tol=TOL_N)  # pyright: ignore[reportArgumentType]  # library hints theta / n as int; floats are right
    except Exception:
        out = None
    else:
        my, mz = r.m_y / 1e6, r.m_z / 1e6
        et = extreme_tension(bs, r.eps_a, r.chi_y, r.chi_z)
        out = (math.hypot(my, mz), my, mz, phi_aashto(et, bs.fy, bs.Es), et)
    bs.memo[k] = out
    return out


STRENGTH_CACHE = "s1"       # bump when strength() or its inputs change


def _strength_file(key: str) -> str:
    h = hashlib.sha256((key + f"|strength|{TOL_N}|{STRENGTH_CACHE}").encode()).hexdigest()[:24]
    return os.path.join(_cache_dir(), h + "_s.json")


def load_strength_cache(bs: BuiltSection, key: str) -> None:
    """P-M curve and key-point results of earlier runs of this section (JSON: floats come back exactly)."""
    bs.memo_key = key
    try:
        with open(_strength_file(key), encoding="utf-8") as fh:
            for th, p, out in json.load(fh):
                bs.memo.setdefault((float(th), float(p)), tuple(float(v) for v in out) if out is not None else None)
    except (OSError, ValueError, TypeError):
        pass
    bs.memo_saved = len(bs.memo)


def save_strength_cache(bs: BuiltSection) -> None:
    if not bs.memo_key or len(bs.memo) == bs.memo_saved:
        return
    f = _strength_file(bs.memo_key)
    tmp = f"{f}.{os.getpid()}.tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump([[th, p, list(out) if out is not None else None] for (th, p), out in bs.memo.items()], fh)
        os.replace(tmp, f)
        bs.memo_saved = len(bs.memo)
    except OSError:
        pass


def axial_limits(bs: BuiltSection) -> tuple[float, float]:
    """(pure tension, pure compression) nominal, kN compression +."""
    c = bs.sec.section_calculator
    return -c.n_max / 1e3, -c.n_min / 1e3


def lib_curve(bs: BuiltSection, theta: float, n_levels: int = 72) -> dict:
    """Library nominal and design curves at one neutral-axis angle."""
    pt, pc = axial_limits(bs)
    nom, des = [(pc, 0.0)], [(pc * 0.75, 0.0)]
    for p in np.linspace(pc, pt, n_levels + 2)[1:-1]:
        s = strength(bs, theta, float(p))
        if s:
            nom.append((float(p), s[0])); des.append((float(p) * s[3], s[0] * s[3]))
    nom.append((pt, 0.0)); des.append((pt * 0.9, 0.0))
    return {"nominal": nom, "design": des}


def _interp_m(curve: list, p: float) -> float | None:
    pts = sorted(curve)
    ps = [a for a, _ in pts]
    if p < ps[0] or p > ps[-1]:
        return None
    return float(np.interp(p, ps, [b for _, b in pts]))


def compare_pm(bs: BuiltSection, gsd_design: list, theta_deg: float, gsd_detail: list | None = None) -> dict:
    """gsd_design: GSD design curve [(Pu, Mu)] at this angle. gsd_detail: export 'P-M detail' rows at this angle
    [(Pu, My, Mz, eps_st, phi)] when the export is found (gives GSD's phi -> nominal comparison)."""
    th = math.radians(theta_deg)
    cur = lib_curve(bs, th)
    pts = []
    for k, (pu, mu) in enumerate(gsd_design):
        m_lib = _interp_m(cur["design"], pu)
        row = {"Pu": pu, "Mu_gsd": mu, "Mu_lib": m_lib,
               "diff": (m_lib / mu - 1) * 100 if (m_lib is not None and mu > 1e-6) else None}
        if gsd_detail and k < len(gsd_detail) and gsd_detail[k][4]:
            fg = gsd_detail[k][4]
            pn, mn = pu / fg, mu / fg
            s = strength(bs, th, pn)
            row.update({"phi_gsd": fg, "Pn": pn, "Mn_gsd": mn,
                        "Mn_lib": s[0] if s else None, "phi_lib": s[3] if s else None,
                        "diff_n": (s[0] / mn - 1) * 100 if (s and mn > 1e-6) else None})
        pts.append(row)
    return {"theta": theta_deg, "points": pts, "lib_nominal": cur["nominal"], "lib_design": cur["design"]}


# ---------------------------------------------------------------------------- key points (pure bending, balanced)

def lib_balanced(bs: BuiltSection, theta: float, iters: int = 40):
    """Library balanced point at one neutral-axis angle: concrete at ecu and the extreme bar at fy / Es.
    Returns (Pb kN, Mb kNm) nominal, by bisection on P (the extreme bar strain falls as P grows)."""
    ey = bs.fy / bs.Es
    lo, hi = 0.0, axial_limits(bs)[1] * 0.98
    s_lo, s_hi = strength(bs, theta, lo), strength(bs, theta, hi)
    if not s_lo or not s_hi or s_lo[4] < ey or s_hi[4] > ey:
        return None
    best = None
    for _ in range(iters):
        mid = 0.5 * (lo + hi)
        s = strength(bs, theta, mid)
        if not s:
            return None
        best = (mid, s[0])
        if s[4] > ey:
            lo = mid
        else:
            hi = mid
        if hi - lo < 1e-5 * max(abs(hi), 1.0):
            break
    return best


def _cross(xs, ys, x0):
    """linear interpolation of y at the first place where x passes x0 (going up the list)"""
    for k in range(len(xs) - 1):
        a, b = xs[k], xs[k + 1]
        if a is None or b is None:
            continue
        if (a - x0) * (b - x0) <= 0 and a != b:
            t = (x0 - a) / (b - a)
            return ys[k] + t * (ys[k + 1] - ys[k])
    return None


def gsd_key_points(design: list | None, detail: list | None, fy: float, Es: float) -> dict:
    """GSD's pure-bending and balanced points at one angle. design: [(Pu, Mu)] design curve (data sheet);
    detail: export 'P-M detail' rows [(Pu, My, Mz, eps_st, phi)] at that angle (eps_st = net tensile strain)."""
    out = {}
    if detail:
        rows = [r for r in detail if None not in r[:5] and r[4]]
        pu = [r[0] for r in rows]
        m = [math.hypot(r[1], r[2]) for r in rows]
        pn = [r[0] / r[4] for r in rows]
        mn = [math.hypot(r[1], r[2]) / r[4] for r in rows]
        out["phiMn0"] = _cross(pu, m, 0.0)
        out["Mn0"] = _cross(pn, mn, 0.0)
        ey = fy / Es
        eps = [r[3] for r in rows]
        k = next((i for i in range(len(eps) - 1) if eps[i] <= ey < eps[i + 1]), None)
        if k is not None:
            t = (ey - eps[k]) / (eps[k + 1] - eps[k])
            out["Pb"] = pn[k] + t * (pn[k + 1] - pn[k])
            out["Mb"] = mn[k] + t * (mn[k + 1] - mn[k])
    elif design:
        pts = sorted(design)
        out["phiMn0"] = _cross([p for p, _ in pts], [q for _, q in pts], 0.0)
    return out


def key_points(bs: BuiltSection, angles: dict) -> list:
    """angles: {deg: (gsd design [(Pu, Mu)] or None, export detail rows or None)}.
    Rows (label, GSD, library, diff %, note) for phi Mn and Mn at P = 0 and the balanced point Pb / Mb."""
    rows = []
    d = lambda lib, g: (lib / g - 1) * 100 if (lib is not None and g not in (None, 0)) else None
    for deg, (design, detail) in angles.items():
        th = math.radians(deg)
        g = gsd_key_points(design, detail, bs.fy, bs.Es)
        s0 = strength(bs, th, 0.0)
        bal = lib_balanced(bs, th)
        no_exp = "" if detail else "GSD için dışa aktarım dosyası gerekli"
        lib_phi = s0[0] * s0[3] if s0 else None
        rows.append((f"φMn, P = 0, açı {deg:g}° (kNm)", g.get("phiMn0"), lib_phi, d(lib_phi, g.get("phiMn0")),
                     f"φ kütüphane {s0[3]:.3f}" if s0 else ""))
        rows.append((f"Mn, P = 0, açı {deg:g}° (kNm)", g.get("Mn0"), s0[0] if s0 else None,
                     d(s0[0] if s0 else None, g.get("Mn0")), no_exp))
        rows.append((f"Dengeli nokta Pb, açı {deg:g}° (kN)", g.get("Pb"), bal[0] if bal else None,
                     d(bal[0] if bal else None, g.get("Pb")), no_exp or "εcu = 0,003, en dış çubuk εy = fy / Es; nominal"))
        rows.append((f"Dengeli nokta Mb, açı {deg:g}° (kNm)", g.get("Mb"), bal[1] if bal else None,
                     d(bal[1] if bal else None, g.get("Mb")), no_exp or "nominal"))
    return rows


# ---------------------------------------------------------------------------- ratios

def _cache_dir() -> str:
    d = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "nm_check", "cache")
    os.makedirs(d, exist_ok=True)
    return d


class Surface:
    """Convex N-My-Mz design surface (P kN compression +, My, Mz kNm): radial ratios, the P-M curve along one moment
    direction and the My-Mz contour at one P - all from the same hull, so the pictures and the ratios agree."""

    def __init__(self, pts):
        pts = np.asarray(pts, float)
        self.hull = ConvexHull(pts)
        self.nrm, self.off = self.hull.equations[:, :3], self.hull.equations[:, 3]
        self.pmin, self.pmax = float(pts[:, 0].min()), float(pts[:, 0].max())

    def _reach(self, o, d) -> float:
        den = self.nrm @ d
        ok = den > 1e-12
        if not ok.any():
            return math.inf
        return float((-(self.nrm[ok] @ o + self.off[ok]) / den[ok]).min())

    def ratio(self, pu, my, mz) -> float:
        v = np.array([pu, my, mz], float)
        if not np.any(np.abs(v) > 1e-9):
            return 0.0
        t = self._reach(np.zeros(3), v)
        return float(1 / t) if t > 0 else math.inf

    def m_along(self, p, alpha) -> float | None:
        """capacity moment at axial load p in the moment direction alpha (rad, from +My towards +Mz)"""
        if not (self.pmin < p < self.pmax):
            return None
        return self._reach(np.array([p, 0.0, 0.0]), np.array([0.0, math.cos(alpha), math.sin(alpha)]))

    def pm_curve(self, alpha, n=80) -> list:
        ps = np.linspace(self.pmin, self.pmax, n + 2)
        out = [(self.pmax, 0.0)]
        for p in ps[-2:0:-1]:
            m = self.m_along(float(p), alpha)
            if m is not None and math.isfinite(m):
                out.append((float(p), m))
        out.append((self.pmin, 0.0))
        return out

    def contour(self, p, n=72) -> list:
        out = []
        for k in range(n + 1):
            a = 2 * math.pi * k / n
            m = self.m_along(p, a)
            if m is None or not math.isfinite(m):
                return []
            out.append((m * math.cos(a), m * math.sin(a)))
        return out


def gsd_points_surface(detail: dict):
    pts = [(r[0], r[1], r[2]) for a, rows in detail.items() if a is not None and abs(a / 15 - round(a / 15)) < 1e-6
           for r in rows if None not in r[:3]]
    return Surface(pts) if len(pts) >= 20 else None


def gsd_point_ratios(detail: dict, loads: list) -> dict:
    """Radial ratio of each load against the hull of GSD's own regular design points (export 'P-M detail', angles in
    15 deg steps). It reproduces GSD's ratio table to about 2 % (box, 2026-12-01) and shows how much of a difference
    comes from GSD's per-load biaxial curves rather than from the section or materials."""
    pts = [(r[0], r[1], r[2]) for a, rows in detail.items() if a is not None and abs(a / 15 - round(a / 15)) < 1e-6
           for r in rows if None not in r[:3]]
    if len(pts) < 20:
        return {}
    hull = ConvexHull(np.asarray(pts, float))
    nrm, off = hull.equations[:, :3], hull.equations[:, 3]
    out = {}
    for name, pu, my, mz, *_ in loads:
        v = np.array([pu, my, mz], float)
        den = nrm @ v
        ok = den > 1e-12
        if not np.any(np.abs(v) > 1e-9) or not ok.any():
            continue
        out[name] = float(1 / (-off[ok] / den[ok]).min())
    return out


def domain_points(bs: BuiltSection, key: str, num_theta: int = 73, num: int = 150) -> np.ndarray:
    """Nominal N-My-Mz points with the AASHTO phi of each strain plane: [(P kN comp +, My, Mz, phi)], cached per
    section key (the surface takes 15-120 s the first time)."""
    h = hashlib.sha256((key + f"|{num_theta}|{num}|v2").encode()).hexdigest()[:24]
    f = os.path.join(_cache_dir(), h + ".npy")
    if os.path.exists(f):
        return np.load(f)
    dom = bs.sec.section_calculator.calculate_nmm_interaction_domain(num_theta=num_theta, num=num)
    st = np.asarray(dom.strains)
    F = np.asarray(dom.forces)[:, :3]
    B = np.asarray(bs.bars)
    et = (st[:, [0]] - st[:, [2]] * B[:, 0] + st[:, [1]] * B[:, 1]).max(axis=1)
    ecl = bs.fy / bs.Es
    phi = np.clip(0.75 + 0.15 * (et - ecl) / (ETL - ecl), 0.75, 0.9)
    D = np.c_[-F[:, 0] / 1e3, F[:, 1] / 1e6, F[:, 2] / 1e6, phi]
    tmp = f"{f}.{os.getpid()}.tmp"      # worker processes may write the same section at once: write, then swap
    with open(tmp, "wb") as fh:
        np.save(fh, D)
    os.replace(tmp, f)
    return D


def design_domain(bs: BuiltSection, key: str, num_theta: int = 73, num: int = 150) -> np.ndarray:
    """phi-reduced N-My-Mz points [(P kN comp +, My, Mz)]."""
    D = domain_points(bs, key, num_theta, num)
    return D[:, :3] * D[:, [3]]


def nominal_domain(bs: BuiltSection, key: str, num_theta: int = 73, num: int = 150) -> np.ndarray:
    return domain_points(bs, key, num_theta, num)[:, :3]


def gsd_points_surface_nominal(detail: dict):
    """GSD's regular points divided by GSD's own phi of each point (export 'P-M detail')."""
    pts = [(r[0] / r[4], r[1] / r[4], r[2] / r[4]) for a, rows in detail.items()
           if a is not None and abs(a / 15 - round(a / 15)) < 1e-6 for r in rows if None not in r[:3] and r[4]]
    return Surface(pts) if len(pts) >= 20 else None


def _seg_dist(c, A, B):
    """distance from point c to the segments A[i]-B[i] (arrays n x 3)"""
    d = B - A
    L2 = np.einsum("ij,ij->i", d, d)
    t = np.clip(np.einsum("ij,ij->i", c - A, d) / np.where(L2 > 0, L2, 1), 0, 1)
    P = A + d * t[:, None]
    return np.sqrt(np.einsum("ij,ij->i", c - P, c - P))


def gsd_load_curve(blocks: list, load, r_gsd: float, tol: float = 0.01):
    """GSD's own curve of one load: the 'P-M detail' block on which the load's GSD capacity point (load / ratio) lies.
    blocks: [(angle, [(Pu, My, Mz, eps, phi)])]. Returns (angle, rows, relative distance) or None. GSD writes one such
    curve per load after its regular 15 deg curves (2026-12-01: 182 of 220 loads of a box group found within 1e-3)."""
    if not blocks or not r_gsd or r_gsd <= 0:
        return None
    v = np.array(load[:3], float)
    if not np.any(np.abs(v) > 1e-9):
        return None
    c = v / r_gsd
    scale = max(float(np.linalg.norm(c)), 1e-9)
    best = None
    for ang, rows in blocks:
        Q = np.array([r[:3] for r in rows if None not in r[:3]], float)
        if len(Q) < 2:
            continue
        d = float(_seg_dist(c, Q[:-1], Q[1:]).min()) / scale
        if best is None or d < best[2]:
            best = (ang, rows, d)
    return best if best and best[2] <= tol else None


def section_key(prop: dict, emf: bytes, bs: BuiltSection) -> str:
    return hashlib.sha256(emf).hexdigest() + json.dumps(
        {k: prop.get(k) for k in sorted(prop)} | {"fy": bs.fy, "Es": bs.Es}, sort_keys=True, default=str)


def const_p_ratios(bs: BuiltSection, loads: list, key: str) -> dict:
    """Ratio at fixed P (owner 2026-12-08): M / capacity moment of the phi-reduced library surface at the load's own P,
    along the load's own moment direction. name -> (ratio, outside): ratio None for a pure axial load (no moment
    direction) or when P lies outside the surface's P range (outside = True: no moment capacity at that P)."""
    s = Surface(design_domain(bs, key))
    out = {}
    for name, pu, my, mz, *_ in loads:
        m = math.hypot(my, mz)
        if m < 1e-6:
            out[name] = (None, False); continue
        cap = s.m_along(pu, math.atan2(mz, my))
        if cap is None or not math.isfinite(cap) or cap <= 0:
            out[name] = (None, cap is None); continue
        out[name] = (m / cap, False)
    return out


def ratios(bs: BuiltSection, loads: list, key: str) -> list:
    """Radial ratio of each load (Pu, My, Mz) to the phi-reduced library surface."""
    D = design_domain(bs, key)
    hull = ConvexHull(D)
    nrm, off = hull.equations[:, :3], hull.equations[:, 3]
    out = []
    for name, pu, my, mz, *_ in loads:
        v = np.array([pu, my, mz], float)
        if not np.any(np.abs(v) > 1e-9):
            out.append((name, 0.0)); continue
        den = nrm @ v
        ok = den > 1e-12
        t = (-off[ok] / den[ok]).min() if ok.any() else math.inf
        out.append((name, float(1 / t) if t > 0 else math.inf))
    return out
