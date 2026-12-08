"""Run the checks (1 section, 2 P-M, 4 load ratios) for data sheets or GSD export files and return
JSON-ready dicts. Command line:

    python -m nm_check <workbook.xlsm | export.xlsx> [...] [--group 1,3] [--gsd-dir <folder>] [--json out.json]
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time

from . import __version__
from .calc import (compare_pm, const_p_ratios, gsd_point_ratios, key_points, load_strength_cache, ratios, save_strength_cache,
                   section_key)
from .reader import ExportData, GroupData, find_export, read_export, read_workbook
from .section import SectionError, build
from . import report_table, service, stale

AXIAL_LIMIT = 0.2      # Pu / (Ag fck) limit shown in the window (owner 2026-12-01)


def _detail_at(exp: ExportData | None, angle: float):
    if not exp or not exp.detail:
        return None
    for a, rows in exp.detail.items():
        if a is not None and abs(a - angle) < 1e-6:
            return rows
    return None


def analyse(g: GroupData, exp: ExportData | None = None, do_ratios: bool = True, ctx: dict | None = None) -> dict:
    """ctx (optional): receives 'bs', 'prop', 'key', 'exp' for later views (the window)."""
    t0 = time.perf_counter()
    res = {"tool": f"nm_check {__version__}", "book": os.path.basename(g.book), "sheet": g.sheet,
           "group_no": g.group_no, "group_name": g.group_name, "section_type": g.section_type,
           "stamp": g.stamp, "export": os.path.basename(exp.path) if exp else None,
           "notes": list(g.notes), "ok": False}
    if not g.has_gsd:
        res["notes"].append("GSD sonucu yok: kontrol yapılmadı")
        return res
    res["stale"] = stale.check(g, exp)
    res["report"] = report_table.check(g.report, g.ratios) if not g.report.get("error") else         {"state": "none", "note": "rapor tablosu okunamadı: " + g.report["error"]}
    prop = dict(g.prop)
    if exp:     # the export gives what the data sheet leaves out (fy, Es) - used only when its section agrees
        same = exp.prop.get("Area") and abs(exp.prop["Area"] / prop["Area"] - 1) < 1e-6 and \
            abs((exp.prop.get("As") or 0) / prop["As"] - 1) < 1e-6
        if same:
            for k in ("fy", "Es"):
                if exp.prop.get(k):
                    prop[k] = exp.prop[k]
        else:
            res["notes"].append("dışa aktarım dosyası veri sayfasındaki kesitle uyuşmuyor: kullanılmadı")
            exp = None
            res["export"] = None
    try:
        bs = build(prop, g.emf, g.pm)  # pyright: ignore[reportArgumentType]  # has_gsd checked above
    except SectionError as e:
        res["notes"].append(f"kesit kurulamadı: {e}")
        return res
    skey = section_key(prop, g.emf, bs)  # pyright: ignore[reportArgumentType]
    load_strength_cache(bs, skey)
    if ctx is not None:
        ctx.update({"bs": bs, "prop": prop, "key": skey, "exp": exp})
    res["materials"] = {"fck": bs.fc, "fy": bs.fy, "fy_source": bs.fy_source, "Es": bs.Es, "Es_source": bs.Es_source,
                        "beta1": bs.beta1, "law": g.concrete_law, "bars": len(bs.bars), "dbar": bs.dbar}
    res["section"] = {"outline": bs.outline, "holes": bs.holes, "bars": bs.bars, "dbar": bs.dbar,
                      "checks": [{"k": c[0], "gsd": c[1], "lib": c[2], "diff": c[3], "note": c[4]} for c in bs.checks]}
    res["notes"] += bs.notes

    # item 2: angle 0 against the data sheet's GSD curve; 90 against the export when it has that block
    res["pm"] = {"0": compare_pm(bs, g.pm, 0.0, _detail_at(exp, 0.0))}
    d90 = _detail_at(exp, 90.0)
    if d90:
        gsd90 = [(r[0], (r[1] ** 2 + r[2] ** 2) ** 0.5) for r in d90]
        res["pm"]["90"] = compare_pm(bs, gsd90, 90.0, d90)
    else:
        res["pm"]["90"] = compare_pm(bs, [], 90.0, None)

    # pure bending and balanced points, angles 0 and 90
    kp = key_points(bs, {0.0: (g.pm, _detail_at(exp, 0.0)), 90.0: (None, d90)})
    res["key_points"] = [{"k": c[0], "gsd": c[1], "lib": c[2], "diff": c[3], "note": c[4]} for c in kp]

    # item 4
    if do_ratios and g.loads:
        lib = dict(ratios(bs, g.loads, skey))
        own = gsd_point_ratios(exp.detail, g.loads) if exp else {}
        cpr = const_p_ratios(bs, g.loads, skey)
        rows = []
        for name, pu, my, mz, vy, vz, t in g.loads:
            rg = g.ratios.get(name)
            r_gsd = rg[2] if rg and rg[2] is not None else None
            r_lib = lib.get(name)
            kind = "eksenel" if abs(my) < 1e-6 and abs(mz) < 1e-6 else ("iki eksenli" if abs(my) > 1e-6 and abs(mz) > 1e-6 else "tek eksenli")
            rows.append({"name": name, "Pu": pu, "My": my, "Mz": mz, "kind": kind, "r_gsd": r_gsd, "r_lib": r_lib,
                         "n_ratio": pu / (prop["Area"] * prop["fck"]),
                         "r_gsd_pts": own.get(name),
                         "r_constp": cpr[name][0], "r_constp_out": cpr[name][1],
                         "diff": (r_lib / r_gsd - 1) * 100 if (r_gsd and r_lib is not None and r_gsd > 1e-9) else None})
        if any(r["kind"] == "eksenel" for r in rows):
            res["notes"].append("yalnız eksenel yüklerde GSD oranı φ'siz P0'a göre (ölçüldü 2026-12-01); kütüphane φ·P0 kullanır")
        res["loads"] = rows

    # summary
    pts = [p for p in res["pm"]["0"]["points"] if p.get("diff") is not None and p["Mu_gsd"] >= 0.05 * max(q["Mu_gsd"] for q in res["pm"]["0"]["points"])]
    sm = {"area_diff": next((c[3] for c in bs.checks if c[0].startswith("Brüt alan")), None)}
    if pts:
        w = max(pts, key=lambda p: abs(p["diff"]))
        sm.update({"pm_max_diff": w["diff"], "pm_max_at": w["Pu"]})
    if res.get("loads"):
        lg = [r for r in res["loads"] if r["r_gsd"] is not None]
        if lg:
            top = max(lg, key=lambda r: r["r_gsd"])
            sm.update({"r_gsd_max": top["r_gsd"], "r_gsd_max_name": top["name"],
                       "r_lib_max": max(r["r_lib"] for r in res["loads"] if r["r_lib"] is not None),
                       "r_diff_max": max((r["diff"] for r in lg if r["diff"] is not None and r["r_gsd"] >= 0.3
                                          and r["kind"] != "eksenel"), key=abs, default=None),
                       "r_pts_diff_max": max(((r["r_gsd_pts"] / r["r_gsd"] - 1) * 100 for r in lg
                                              if r["r_gsd_pts"] and r["r_gsd"] >= 0.3 and r["kind"] != "eksenel"),
                                             key=abs, default=None)})
    ck = {c[0]: c for c in bs.checks}
    sm["rho"] = ck.get("Donatı oranı ρ = As / Ag (%)", (0, None))[1]
    sm["space_min"] = ck.get("Çubuk aralığı en küçük (mm, merkezden)", (0, 0, None))[2]
    sm["space_max"] = ck.get("Çubuk aralığı en büyük (mm, merkezden)", (0, 0, None))[2]
    kd = [c[3] for c in kp if c[3] is not None]
    if kd:
        sm["kp_max_diff"] = max(kd, key=abs)
    if res.get("loads"):
        top_n = max(res["loads"], key=lambda r: r["n_ratio"])
        sm.update({"n_ratio_max": top_n["n_ratio"], "n_ratio_max_name": top_n["name"], "n_limit": AXIAL_LIMIT,
                   "n_over": sum(1 for r in res["loads"] if r["n_ratio"] > AXIAL_LIMIT)})
    # service stresses, Servis 1 (owner D10-D14): a separate elastic section; the strength results above stay as they are
    if g.loads:
        try:
            res["service"] = service.check(bs, prop, g.loads)
            sm.update(service.summary(res["service"]))
        except Exception as e:      # shown as a note, the strength check stands
            res["service"] = {"rows": [], "notes": [f"servis gerilmeleri hesaplanamadı: {type(e).__name__}: {e}"]}
    res["summary"] = sm
    save_strength_cache(bs)
    res["seconds"] = round(time.perf_counter() - t0, 1)
    res["ok"] = True
    return res


def export_as_group(path: str) -> tuple[GroupData, ExportData]:
    e = read_export(path)
    g = GroupData(book=path, sheet="(GSD dışa aktarımı)", group_no=None,
                  group_name=os.path.splitext(os.path.basename(path))[0], section_type="", stamp=os.path.basename(path),
                  prop=dict(e.prop), concrete_law=e.concrete_law, ratios=dict(e.ratios), loads=list(e.loads), emf=e.emf)
    d0 = _detail_at(e, 0.0) or []
    g.pm = [(r[0] * 1.0, (r[1] ** 2 + r[2] ** 2) ** 0.5) for r in d0]
    return g, e


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="nm_check", description="Independent N-M check of GSD results (structuralcodes).")
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--group", default="", help="group numbers, e.g. 1,3")
    ap.add_argument("--gsd-dir", action="append", default=[], help="folder(s) holding the GSD export files")
    ap.add_argument("--no-ratios", action="store_true")
    ap.add_argument("--json", default="")
    a = ap.parse_args(argv)
    groups = [int(x) for x in a.group.split(",") if x.strip()] or None
    results = []
    for p in a.paths:
        if p.lower().endswith(".xlsx"):
            g, e = export_as_group(p)
            results.append(analyse(g, e, not a.no_ratios))
            continue
        for g in read_workbook(p, groups):
            ep = find_export(g.stamp, a.gsd_dir) if a.gsd_dir else None
            e = read_export(ep) if ep else None
            results.append(analyse(g, e, not a.no_ratios))
    for r in results:
        sm = r.get("summary", {})
        line = f"{r['book']} | {r['sheet']} | grup {r['group_no']} {r['group_name']}: "
        if not r["ok"]:
            line += "; ".join(r["notes"])
        else:
            f = lambda v, d=2: "-" if v is None else f"{v:+.{d}f} %"
            line += (f"alan {f(sm.get('area_diff'), 3)}, P-M en büyük fark {f(sm.get('pm_max_diff'))}"
                     + (f", oran GSD {sm['r_gsd_max']:.3f} / kütüphane {sm['r_lib_max']:.3f}, fark (oran>=0.3) {f(sm.get('r_diff_max'))}"
                        + (f", GSD'nin kendi noktalarıyla {f(sm.get('r_pts_diff_max'))}" if sm.get('r_pts_diff_max') is not None else "")
                        if 'r_gsd_max' in sm else "")
                     + (f", Pu/(Ag·fck) en büyük {sm['n_ratio_max']:.3f} (sınır {sm['n_limit']:g}, aşan {sm['n_over']})"
                        if 'n_ratio_max' in sm else "")
                     + f", φ: {'GSD + AASHTO' if r['export'] else 'AASHTO'}, {r['seconds']} s")
        print(line)
    if a.json:
        with open(a.json, "w", encoding="utf-8") as fh:
            json.dump(results, fh, ensure_ascii=False, indent=1, default=float)
    return 0


if __name__ == "__main__":
    sys.exit(main())
