"""N-M check window (layout B, owner 2026-12-01): pywebview window with a Python bridge.

    python -m nm_check.window [workbook ...] [--gsd-dir <folder>]          the window
    python -m nm_check.window <workbook ...> --static out.html [--group n]  a self-contained page with the results
                                                                            (for checks without a window)
Nothing is written to the workbooks; CSV files only where the user saves them.
"""
from __future__ import annotations

import argparse
import csv
import json
import math
import os
import re
import sys
import threading
import traceback

from . import __version__
from .calc import (Surface, design_domain, gsd_load_curve, gsd_points_surface, gsd_points_surface_nominal,
                   nominal_domain)
from .reader import find_export, read_export, read_workbook
from .run import analyse

UI = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ui", "window.html")
SETTINGS = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "nm_check", "settings.json")
PIER_RE = re.compile(r"_((?:P\d+)|(?:\d+))_[IJ]$", re.I)


def _clean(o):
    """JSON-safe: tuples to lists, inf / nan to None."""
    if isinstance(o, float):
        return o if math.isfinite(o) else None
    if isinstance(o, dict):
        return {k: _clean(v) for k, v in o.items()}
    if isinstance(o, (list, tuple)):
        return [_clean(v) for v in o]
    return o


def pier_of(name: str) -> str:
    m = PIER_RE.search(name or "")
    return m.group(1) if m else ""


class Api:
    def __init__(self, books=None, gsd_dirs=None):
        self._settings = {"gsd_dirs": [], "books": []}
        try:
            with open(SETTINGS, encoding="utf-8") as fh:
                self._settings.update(json.load(fh))
        except Exception:
            pass
        for d in gsd_dirs or []:
            if d not in self._settings["gsd_dirs"]:
                self._settings["gsd_dirs"].append(d)
        self._books = []            # paths in order
        self._groups = {}           # book -> [GroupData]
        self._errors = {}           # book -> text
        self._results = {}          # (book, sheet) -> result dict
        self._ctx = {}              # (book, sheet) -> {'bs','prop','key','exp','lib','gsd'}
        self._lock = threading.Lock()
        self._window = None
        for b in books or []:
            self._open(b)

    # ------------------------------------------------------------ state
    def _save(self):
        try:
            os.makedirs(os.path.dirname(SETTINGS), exist_ok=True)
            with open(SETTINGS, "w", encoding="utf-8") as fh:
                json.dump(self._settings, fh, ensure_ascii=False, indent=1)
        except Exception:
            pass

    def _open(self, path):
        path = os.path.abspath(path)
        if path in self._books:
            return
        self._books.append(path)
        try:
            self._groups[path] = read_workbook(path)
        except Exception as e:  # shown in the window, the others still work
            self._groups[path] = []
            self._errors[path] = f"{type(e).__name__}: {e}"

    def state(self):
        books = []
        for b in self._books:
            gs = []
            for g in self._groups.get(b, []):
                piers = sorted({pier_of(L[0]) for L in g.loads} - {""}, key=lambda s: (len(s), s))
                gs.append({"sheet": g.sheet, "no": g.group_no, "name": g.group_name, "type": g.section_type,
                           "stamp": g.stamp, "has_gsd": g.has_gsd, "loads": len(g.loads), "piers": piers,
                           "done": (b, g.sheet) in self._results})
            books.append({"path": b, "name": os.path.basename(b), "groups": gs, "error": self._errors.get(b)})
        return _clean({"version": __version__, "books": books, "gsd_dirs": self._settings["gsd_dirs"]})

    # ------------------------------------------------------------ actions (called from the page)
    def add_workbook(self):
        import webview
        r = self._window.create_file_dialog(webview.OPEN_DIALOG, allow_multiple=True,
                                           file_types=("Excel (*.xlsm;*.xlsx)", "Tümü (*.*)"))
        for p in r or []:
            self._open(p)
        return self.state()

    def remove_workbook(self, path):
        if path in self._books:
            self._books.remove(path)
            self._groups.pop(path, None)
            self._errors.pop(path, None)
            for k in [k for k in self._results if k[0] == path]:
                self._results.pop(k, None); self._ctx.pop(k, None)
        return self.state()

    def add_gsd_dir(self):
        import webview
        r = self._window.create_file_dialog(webview.FOLDER_DIALOG)
        if r:
            d = r[0] if isinstance(r, (list, tuple)) else r
            if d not in self._settings["gsd_dirs"]:
                self._settings["gsd_dirs"].append(d)
                self._save()
                self._results.clear(); self._ctx.clear()     # results are made again with the export found
        return self.state()

    def remove_gsd_dir(self, d):
        if d in self._settings["gsd_dirs"]:
            self._settings["gsd_dirs"].remove(d)
            self._save()
            self._results.clear(); self._ctx.clear()
        return self.state()

    def reload(self, path):
        """read the workbook again (after the owner saved it) and drop its results"""
        if path in self._books:
            try:
                self._groups[path] = read_workbook(path); self._errors.pop(path, None)
            except Exception as e:
                self._groups[path] = []; self._errors[path] = f"{type(e).__name__}: {e}"
            for k in [k for k in self._results if k[0] == path]:
                self._results.pop(k, None); self._ctx.pop(k, None)
        return self.state()

    def analyse(self, book, sheet):
        try:
            with self._lock:
                if (book, sheet) in self._results:
                    return self._results[(book, sheet)]
                g = next(g for g in self._groups[book] if g.sheet == sheet)
                ep = find_export(g.stamp, self._settings["gsd_dirs"]) if self._settings["gsd_dirs"] else None
                exp = read_export(ep) if ep else None
                ctx = {}
                res = analyse(g, exp, True, ctx)
                for r in res.get("loads") or []:
                    r["pier"] = pier_of(r["name"])
                if ctx:
                    ctx["lib"] = Surface(design_domain(ctx["bs"], ctx["key"]))
                    ctx["lib_nom"] = Surface(nominal_domain(ctx["bs"], ctx["key"]))
                    ex = ctx.get("exp")
                    ctx["gsd"] = gsd_points_surface(ex.detail) if ex else None
                    ctx["gsd_nom"] = gsd_points_surface_nominal(ex.detail) if ex else None
                    ctx["blocks"] = ex.blocks if ex else []
                    res["has_gsd_points"] = ctx["gsd"] is not None
                res = _clean(res)
                self._results[(book, sheet)] = res
                self._ctx[(book, sheet)] = ctx
                return res
        except Exception as e:
            return {"ok": False, "notes": [f"hata: {type(e).__name__}: {e}"], "trace": traceback.format_exc()[-1500:]}

    def load_view(self, book, sheet, name):
        """the picked load: P-M curve along its own moment direction and the My-Mz contour at its P"""
        res, ctx = self._results.get((book, sheet)), self._ctx.get((book, sheet))
        if not res or not ctx:
            return None
        L = next((x for x in res.get("loads") or [] if x["name"] == name), None)
        if not L:
            return None
        return _clean(self._view(ctx, L))

    @staticmethod
    def _view(ctx, L):
        """Every layer of the 0 / 90 deg view, along the load's own moment direction (P-M) and at its P (My-Mz):
        library design (pm_lib) and nominal (pm_lib_nom) cut from the library surfaces; GSD real / GSD / phi from
        GSD's own curve of this load when the export has it (gsd_load: points with phi), else cut from the surface
        of GSD's regular points (pm_gsd / pm_gsd_nom). Capacity points: load / ratio for GSD and the library."""
        alpha = math.atan2(L["Mz"], L["My"])
        M = math.hypot(L["My"], L["Mz"])
        out = {"name": L["name"], "alpha": math.degrees(alpha), "Pu": L["Pu"], "My": L["My"], "Mz": L["Mz"], "M": M,
               "r_gsd": L.get("r_gsd"), "r_lib": L.get("r_lib"),
               "pm_lib": ctx["lib"].pm_curve(alpha), "mm_lib": ctx["lib"].contour(L["Pu"]),
               "pm_lib_nom": ctx["lib_nom"].pm_curve(alpha), "mm_lib_nom": ctx["lib_nom"].contour(L["Pu"])}
        if ctx.get("gsd"):
            out["pm_gsd"] = ctx["gsd"].pm_curve(alpha)
            out["mm_gsd"] = ctx["gsd"].contour(L["Pu"])
        if ctx.get("gsd_nom"):
            out["pm_gsd_nom"] = ctx["gsd_nom"].pm_curve(alpha)
            out["mm_gsd_nom"] = ctx["gsd_nom"].contour(L["Pu"])
        hit = gsd_load_curve(ctx.get("blocks") or [], (L["Pu"], L["My"], L["Mz"]), L.get("r_gsd"))
        if hit:
            ang, rows, dist = hit
            pts = [{"Pu": r[0], "M": math.hypot(r[1], r[2]), "My": r[1], "Mz": r[2], "phi": r[4],
                    "Pn": (r[0] / r[4]) if r[4] else None, "Mn": (math.hypot(r[1], r[2]) / r[4]) if r[4] else None}
                   for r in rows if None not in r[:3]]
            out["gsd_load"] = {"angle": ang, "dist": dist, "points": pts}
        for k, r in (("cap_gsd", L.get("r_gsd")), ("cap_lib", L.get("r_lib"))):
            if r and r > 0:
                out[k] = {"Pu": L["Pu"] / r, "M": M / r, "My": L["My"] / r, "Mz": L["Mz"] / r}
        return out

    def save_csv(self, book, sheet):
        import webview
        res = self._results.get((book, sheet))
        if not res or not res.get("ok"):
            return "sonuç yok"
        base = re.sub(r"[^\w,.-]+", "_", f"NM_{res['sheet']}")
        r = self._window.create_file_dialog(webview.SAVE_DIALOG, save_filename=base + ".csv",
                                           file_types=("CSV (*.csv)",))
        if not r:
            return ""
        path = r[0] if isinstance(r, (list, tuple)) else r
        write_csv(res, path)
        return path


def write_csv(res: dict, path: str):
    """Turkish Excel: ';' separator, ',' decimals."""
    f = lambda v: "" if v is None else (f"{v:.6g}".replace(".", ",") if isinstance(v, float) else str(v))
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow([f"N-M kontrolü {res.get('tool', '')}", res["book"], res["sheet"], res.get("stamp", "")])
        st, rp = res.get("stale") or {}, res.get("report") or {}
        w.writerow(["GSD güncel mi", st.get("state", ""), " | ".join(st.get("lines") or [])])
        w.writerow(["Rapor tablosu", rp.get("state", ""), rp.get("note", ""), f"eşit {rp.get('equal', '')} / {rp.get('calculated', '')}"])
        w.writerow([]); w.writerow(["Kesit", "GSD", "Kütüphane", "Fark %", "Not"])
        for c in res["section"]["checks"] + res.get("key_points", []):
            w.writerow([c["k"], f(c["gsd"]), f(c["lib"]), f(c["diff"]), c["note"]])
        for a, pm in res["pm"].items():
            if not pm["points"]:
                continue
            w.writerow([]); w.writerow([f"P-M açı {a}", "Pu", "Mu GSD", "Mu kütüphane", "Fark %", "φ GSD", "φ AASHTO",
                                        "Pn", "Mn GSD", "Mn kütüphane", "Fark % (nominal)"])
            for p in pm["points"]:
                w.writerow(["", f(p["Pu"]), f(p["Mu_gsd"]), f(p["Mu_lib"]), f(p["diff"]), f(p.get("phi_gsd")),
                            f(p.get("phi_lib")), f(p.get("Pn")), f(p.get("Mn_gsd")), f(p.get("Mn_lib")), f(p.get("diff_n"))])
        if res.get("loads"):
            w.writerow([]); w.writerow(["Yük", "Ayak/eleman", "Tür", "Pu", "My", "Mz", "Oran GSD", "Oran kütüphane",
                                        "Oran GSD noktaları", "Fark %", "Pu / (Ag fck)"])
            for L in res["loads"]:
                w.writerow([L["name"], L.get("pier", ""), L["kind"], f(L["Pu"]), f(L["My"]), f(L["Mz"]), f(L["r_gsd"]),
                            f(L["r_lib"]), f(L.get("r_gsd_pts")), f(L["diff"]), f(L.get("n_ratio"))])


def static_page(api: Api, out: str, views_per_group: int = 3):
    """Self-contained page with every result (no Python needed to view it): used for checks without a window."""
    data = {"state": api.state(), "results": {}, "views": {}}
    for b in api._books:
        for g in api._groups[b]:
            if not g.has_gsd:
                continue
            res = api.analyse(b, g.sheet)
            key = b + "|" + g.sheet
            data["results"][key] = res
            if res.get("ok") and res.get("loads"):
                top = sorted((L for L in res["loads"] if L["r_gsd"] is not None), key=lambda L: -L["r_gsd"])[:views_per_group]
                for L in top:
                    data["views"][key + "|" + L["name"]] = api.load_view(b, g.sheet, L["name"])
    html = open(UI, encoding="utf-8").read()
    inject = "<script>window.NM_STATIC = " + json.dumps(_clean(data), ensure_ascii=False) + ";</script>"
    html = html.replace("<!--NM_STATIC-->", inject)
    with open(out, "w", encoding="utf-8") as fh:
        fh.write(html)
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(prog="nm_check.window")
    ap.add_argument("books", nargs="*")
    ap.add_argument("--gsd-dir", action="append", default=[])
    ap.add_argument("--args-file", default="", help="UTF-8 text file: one workbook path per line (from the macro)")
    ap.add_argument("--static", default="")
    ap.add_argument("--group", default="")
    ap.add_argument("--hidden", action="store_true", help="smoke test: open hidden, call the page, close")
    ap.add_argument("--smoke-out", default="", help="smoke test: write the result to this file")
    a = ap.parse_args(argv)
    books = list(a.books)
    if a.args_file:
        with open(a.args_file, encoding="utf-8-sig") as fh:
            books += [ln.strip() for ln in fh if ln.strip()]
        # the macro writes a fresh file to %TEMP% for every start; it is not needed after this
        if os.path.basename(a.args_file).lower().startswith("nm_check_args_"):
            try:
                os.remove(a.args_file)
            except OSError:
                pass
    api = Api(books, a.gsd_dir)
    if a.group:
        keep = {int(x) for x in a.group.split(",") if x.strip()}
        for b in api._books:
            api._groups[b] = [g for g in api._groups[b] if g.group_no in keep or g.group_no is None and not keep]
    if a.static:
        print(static_page(api, a.static))
        return 0
    import webview
    html = open(UI, encoding="utf-8").read().replace("<!--NM_STATIC-->", "")
    api._window = webview.create_window(f"N-M kontrolü · structuralcodes · {__version__}", html=html, js_api=api,
                                       width=1320, height=900, min_size=(900, 600), hidden=a.hidden)
    if a.hidden:
        def smoke(win):
            import time
            r = None
            for _ in range(150):
                try:
                    r = win.evaluate_js("window.__nmState || null")
                    if r:
                        break
                except Exception:
                    pass
                time.sleep(0.2)
            line = "smoke: " + json.dumps(r, ensure_ascii=False)[:400]
            print(line)
            if a.smoke_out:
                with open(a.smoke_out, "w", encoding="utf-8") as fh:
                    fh.write(line + chr(10))
            win.destroy()
        webview.start(smoke, api._window, private_mode=True)
    else:
        webview.start(private_mode=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
