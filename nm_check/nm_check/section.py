"""Build a structuralcodes section that mirrors a GSD section: outline, holes and bars from GSD's section
picture, size from GSD's Property block, materials as GSD prints them (Whitney block, bilinear steel).

Units inside: N, mm, MPa. Picture x = section y (horizontal), picture y (down) = -z.
"""
from __future__ import annotations

import math
from dataclasses import dataclass, field

from shapely.geometry import Polygon
from structuralcodes.geometry import CompoundGeometry, SurfaceGeometry, add_reinforcement
from structuralcodes.materials.basic import GenericMaterial
from structuralcodes.materials.constitutive_laws import UserDefined
from structuralcodes.sections import BeamSection
from structuralcodes.sections.section_integrators import MarinIntegrator

from .emf import read_emf

SECTION_BRUSH = "#d5ffff"
HOLE_BRUSH = "#ffffff"
BAR_BRUSH = "#000080"
ES_DEFAULT = 200_000.0      # MPa, assumed when the workbook has no Es (owner's GSD prints 200 GPa)
ECU = 0.003                 # AASHTO 5.6.2.1
EPS_SU = 0.05               # steel strain limit of the solver; GSD's bilinear steel has none
AREA_TOL = 0.001            # outline area against GSD Area: 0.1 %
FAST = True                 # FastMarinIntegrator (bit-equal); False = the library's own, for A/B checks


class FastMarinIntegrator(MarinIntegrator):
    """The library's Marin integrator, without rotating the bar objects it then throws away.

    structuralcodes 0.7.3 rotates the whole geometry (every bar as a shapely object) before each integration, but
    once the bar arrays (integration_data) exist it integrates the bars from those arrays and uses only the rotated
    surfaces. Measured 2026-12-04 on a 336-bar box: 86 % of the run time went to rotating bars. Here only the surfaces
    are rotated when the arrays exist: the same rotation of the same numbers, so the results are bit-equal."""

    def _rotate_geometry(self, geo, strain, **kwargs):
        if kwargs.get("integration_data") is None or not isinstance(geo, CompoundGeometry):
            return super()._rotate_geometry(geo, strain, **kwargs)
        surfaces = CompoundGeometry(geometries=list(geo.geometries))
        return super()._rotate_geometry(surfaces, strain, **kwargs)


class SectionError(Exception):
    """The section cannot be built in a way that matches GSD (the reason is the message)."""


@dataclass
class BuiltSection:
    sec: BeamSection
    outline: list                 # [(y, z)] mm
    holes: list                   # [[(y, z)]] mm
    bars: list                    # [(y, z)] mm
    dbar: float                   # mm (equal bars, from As / count)
    fc: float                     # MPa
    fy: float
    Es: float
    As: float                     # mm2
    beta1: float
    fy_source: str
    Es_source: str
    checks: list = field(default_factory=list)   # [(label, gsd, lib, diff %, note)]
    notes: list = field(default_factory=list)
    memo: dict = field(default_factory=dict)     # (theta, P) -> strength() result (calc.load_strength_cache)
    memo_key: str = ""
    memo_saved: int = 0


def _inertia(pts):
    """Area and second moments (about the centroid) of a simple polygon in its own units."""
    n = len(pts)
    a = cx = cy = 0.0
    for i in range(n):
        x0, y0 = pts[i]; x1, y1 = pts[(i + 1) % n]
        c = x0 * y1 - x1 * y0
        a += c; cx += (x0 + x1) * c; cy += (y0 + y1) * c
    a *= 0.5
    cx /= 6 * a; cy /= 6 * a
    ixx = iyy = 0.0
    for i in range(n):
        x0, y0 = pts[i][0] - cx, pts[i][1] - cy
        x1, y1 = pts[(i + 1) % n][0] - cx, pts[(i + 1) % n][1] - cy
        c = x0 * y1 - x1 * y0
        ixx += (y0 * y0 + y0 * y1 + y1 * y1) * c
        iyy += (x0 * x0 + x0 * x1 + x1 * x1) * c
    return abs(a), abs(ixx) / 12, abs(iyy) / 12


def beta1_aashto(fc: float) -> float:
    return max(0.65, min(0.85, 0.85 - 0.05 * (fc - 28.0) / 7.0))


def build(prop: dict, emf: bytes, pm_design: list | None = None, integrator: str = "marin") -> BuiltSection:
    """prop: GSD Property in SI (kN/m2, m2, m4, m) as reader.parse_property returns it.
    pm_design: GSD design curve [(Pu, Mu)] (kN) - used for fy when Property has none."""
    need = [k for k in ("fck", "As", "Area", "cy", "cz") if prop.get(k) is None]
    if need:
        raise SectionError("GSD Property eksik: " + ", ".join(need))
    if not emf:
        raise SectionError("kesit resmi (GSD_KESIT) bulunamadı")
    pic = read_emf(emf)
    outers = [s for s in pic.polygons if s.brush == SECTION_BRUSH and len(s.points) > 2]
    if not outers:      # older pictures: the largest polygon is the section
        outers = sorted((s for s in pic.polygons if len(s.points) > 2), key=lambda s: -Polygon(s.points).area)[:1]
    if not outers:
        raise SectionError("kesit resminde kesit çizgisi yok")
    outer = max(outers, key=lambda s: Polygon(s.points).area).points
    po = Polygon(outer)
    holes = [s.points for s in pic.polygons
             if s.brush == HOLE_BRUSH and len(s.points) > 2 and po.contains(Polygon(s.points))]
    bars_e = [e for e in pic.ellipses if e[4] == BAR_BRUSH] or list(pic.ellipses)
    if not bars_e:
        raise SectionError("kesit resminde donatı yok")

    xs = [p[0] for p in outer]; ys = [p[1] for p in outer]
    W, H = max(xs) - min(xs), max(ys) - min(ys)
    cx, cy = (max(xs) + min(xs)) / 2, (max(ys) + min(ys)) / 2
    s = 2 * prop["cy"] * 1000.0 / W                    # mm per picture unit: width = 2 x Centroid(y)
    tr = lambda pts: [((x - cx) * s, -(y - cy) * s) for x, y in pts]
    outline, holes_mm = tr(outer), [tr(h) for h in holes]
    bars = [((e[0] - cx) * s, -(e[1] - cy) * s) for e in bars_e]

    checks, notes = [], []
    h_lib, h_gsd = H * s, 2 * prop["cz"] * 1000.0
    checks.append(("Yükseklik (m), 2 × ağırlık merkezi z", h_gsd / 1000, h_lib / 1000, (h_lib / h_gsd - 1) * 100,
                   "simetrik kesit varsayımı"))
    a_out, ixx_o, iyy_o = _inertia(outline)
    a_h = ixx_h = iyy_h = 0.0
    for h in holes_mm:
        a, ix, iy = _inertia(h)
        a_h += a; ixx_h += ix; iyy_h += iy      # holes are centred on the section axes (symmetric)
    area = (a_out - a_h) / 1e6
    d_area = (area / prop["Area"] - 1)
    checks.append(("Brüt alan (m²)", prop["Area"], area, d_area * 100, f"{len(holes)} boşluk" if holes else ""))
    if prop.get("Iyy"):
        iyy_lib = (ixx_o - ixx_h) / 1e12            # about the horizontal axis (bending My)
        checks.append(("Atalet Iyy (m⁴)", prop["Iyy"], iyy_lib, (iyy_lib / prop["Iyy"] - 1) * 100, ""))
    if prop.get("Izz"):
        izz_lib = (iyy_o - iyy_h) / 1e12
        checks.append(("Atalet Izz (m⁴)", prop["Izz"], izz_lib, (izz_lib / prop["Izz"] - 1) * 100, ""))
    if abs(d_area) > AREA_TOL:
        raise SectionError(f"kesit alanı GSD ile uyuşmuyor: {area:.6f} / {prop['Area']:.6f} m² ({d_area*100:+.3f} %)")

    As = prop["As"] * 1e6
    nb = len(bars)
    dbar = math.sqrt(4 * As / nb / math.pi)
    by = sum(b[0] for b in bars) / nb; bz = sum(b[1] for b in bars) / nb
    checks.append(("Donatı alanı As (m²)", prop["As"], prop["As"], 0.0, f"{nb} çubuk × Ø{dbar:.1f} mm (eşit çubuk varsayımı)"))
    rho_gsd, rho_lib = prop["As"] / prop["Area"] * 100, prop["As"] / area * 100
    checks.append(("Donatı oranı ρ = As / Ag (%)", rho_gsd, rho_lib, (rho_lib / rho_gsd - 1) * 100,
                   "As her iki sütunda GSD'den; Ag = brüt alan (GSD / resimden), fark yalnız alan farkı"))
    checks.append(("Çubuk sayısı (resimden)", None, float(nb), None, "GSD dışa aktarımı çubuk sayısı vermez"))
    checks.append(("Çubuk çapı Ø (mm), As / sayı", None, dbar, None, "eşit çubuk varsayımı"))
    if nb > 1:
        nn = []
        for i, (y0, z0) in enumerate(bars):
            nn.append(min(math.hypot(y0 - y1, z0 - z1) for j, (y1, z1) in enumerate(bars) if j != i))
        checks.append(("Çubuk aralığı en küçük (mm, merkezden)", None, min(nn), None,
                       f"en yakın komşu; net {min(nn) - dbar:.0f} mm"))
        checks.append(("Çubuk aralığı en büyük (mm, merkezden)", None, max(nn), None,
                       f"en yakın komşu; net {max(nn) - dbar:.0f} mm"))
    checks.append(("Donatı merkezi kayması y / z (mm)", 0.0, max(abs(by), abs(bz)), None, f"{by:.1f} / {bz:.1f} (resim yuvarlaması)"))
    widths = sorted({round(e[2] * s) for e in bars_e})
    if len(widths) > 1 and widths[-1] - widths[0] > 6:
        notes.append(f"resimde farklı çubuk boyları: {widths[0]}-{widths[-1]} mm (eşit çubuk alanı kullanıldı)")

    fc = prop["fck"] / 1000.0
    if prop.get("fy"):
        fy, fy_src = prop["fy"] / 1000.0, "GSD Property"
    elif pm_design:
        fy, fy_src = -min(p for p, _m in pm_design) / (0.9 * prop["As"]) / 1000.0, "GSD eğrisinin çekme ucundan (0,9·fy·As)"
    else:
        raise SectionError("fy bulunamadı (ne Property ne GSD eğrisi)")
    Es, es_src = (prop["Es"] / 1000.0, "GSD Property") if prop.get("Es") else (ES_DEFAULT, "varsayım 200 GPa")

    b1 = beta1_aashto(fc)
    e0 = ECU * (1 - b1)
    sc = 0.85 * fc
    conc = GenericMaterial(density=2500, name="Whitney",
                           constitutive_law=UserDefined([-ECU, -e0 - 1e-9, -e0, 0.0, 0.1], [-sc, -sc, 0.0, 0.0, 0.0],
                                                        eps_u=(-ECU, 0.1)))
    ey = fy / Es
    sig_c = lambda e: -sc if (-ECU <= e < -e0) else 0.0
    xs_ = sorted({-ECU, -ey, -e0 - 1e-9, -e0, 0.0, ey, EPS_SU})
    steel = GenericMaterial(density=7850, name="Bilinear net",
                            constitutive_law=UserDefined(xs_, [max(-fy, min(fy, Es * e)) - sig_c(e) for e in xs_],
                                                         eps_u=(-ECU, EPS_SU)))
    geom = SurfaceGeometry(Polygon(outline, holes_mm), conc, concrete=True)
    for y, z in bars:
        geom = add_reinforcement(geom, (y, z), dbar, steel)
    sec = BeamSection(geom, integrator=integrator)  # pyright: ignore[reportArgumentType]  # "marin" or "fiber" by the callers
    if integrator == "marin" and FAST:
        sec.section_calculator.integrator = FastMarinIntegrator()
    return BuiltSection(sec=sec, outline=outline, holes=holes_mm, bars=bars, dbar=dbar, fc=fc, fy=fy, Es=Es, As=As,
                        beta1=b1, fy_source=fy_src, Es_source=es_src, checks=checks, notes=notes)
