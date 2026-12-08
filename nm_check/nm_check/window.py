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
import multiprocessing as mp
import os
import re
import sys
import threading
import traceback
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor
from typing import Any
from concurrent.futures.process import BrokenProcessPool

from . import __version__, service
from .calc import (Surface, design_domain, domain_points, gsd_load_curve, gsd_points_surface,
                   gsd_points_surface_nominal, nominal_domain)
from .reader import find_export, read_export, read_workbook
from .run import analyse
from .section import build

MAX_WORKERS = 8         # groups calculated at the same time (each in its own process, about 200 MB each)

UI = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ui", "window.html")
ICON = os.path.join(os.path.dirname(UI), "icon.ico")   # window + taskbar logo (source icon.svg)
APP_ID = "Bridge.NMKontrolu"                            # own taskbar button, not grouped under pythonw.exe


def _own_taskbar_id() -> None:
    """Give the process its own taskbar id so Windows shows the window's icon instead of Python's."""
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
    except Exception:
        pass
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


def _job(g, ep):
    """One group, in a worker process (or in the window's process when the pool cannot run). Returns
    (result, prop, key, export): the window rebuilds the section and the surfaces from the domain cache file."""
    exp = read_export(ep) if ep else None
    ctx = {}
    res = analyse(g, exp, True, ctx)
    if not ctx:
        return res, None, None, None
    domain_points(ctx["bs"], ctx["key"])        # the cache file the window reads (ratios made it unless no loads)
    return res, ctx["prop"], ctx["key"], ctx["exp"]


class Api:
    def __init__(self, books=None, gsd_dirs=None):
        self._settings = {"gsd_dirs": [], "books": [], "gamma_e": 1.0}     # γe: AASHTO 5.6.7, typed in the window (D11)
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
        self._jobs = {}             # (book, sheet) -> Future of a group being calculated
        self._pool = None
        self._pool_dead = False     # the pool could not start or broke: groups run in this process, one at a time
        self._window: Any = None  # the pywebview window, set in main()
        for b in books or []:
            self._open(b)

    # ------------------------------------------------------------ worker processes
    def _get_pool(self):
        if self._pool is None and not self._pool_dead:
            try:
                n = max(1, min(MAX_WORKERS, (os.cpu_count() or 2) - 1))
                self._pool = ProcessPoolExecutor(max_workers=n, mp_context=mp.get_context("spawn"))
            except Exception:
                self._pool_dead = True
        return self._pool

    def close(self):
        """Stop the worker processes (window closed): running groups are dropped."""
        pool, self._pool, self._pool_dead = self._pool, None, True
        if pool is None:
            return
        procs = list((getattr(pool, "_processes", None) or {}).values())
        pool.shutdown(wait=False, cancel_futures=True)
        for p in procs:
            try:
                p.terminate()
            except Exception:
                pass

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
        return _clean({"version": __version__, "books": books, "gsd_dirs": self._settings["gsd_dirs"],
                       "gamma_e": self._gamma()})

    def _gamma(self) -> float:
        try:
            v = float(self._settings.get("gamma_e", 1.0))
            return v if 0 < v <= 2 else 1.0
        except (TypeError, ValueError):
            return 1.0

    def set_gamma_e(self, value):
        """γe typed in the window ('0,75' or '0.75'); kept in the window settings, never in a workbook (D11)."""
        try:
            v = float(str(value).replace(",", "."))
        except ValueError:
            return self.state()
        if 0 < v <= 2:
            self._settings["gamma_e"] = v
            self._save()
        return self.state()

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
            for k in [k for k in self._jobs if k[0] == path]:
                self._jobs.pop(k, None)     # a running job finishes, but its result is not kept
        return self.state()

    def analyse(self, book, sheet):
        """One group. pywebview calls this in its own thread per call, so the page can ask for every group at once:
        each runs in a worker process; a second call for a group already running waits for the same job."""
        k = (book, sheet)
        try:
            with self._lock:
                if k in self._results:
                    return self._results[k]
                g = next(g for g in self._groups[book] if g.sheet == sheet)
                ep = find_export(g.stamp, self._settings["gsd_dirs"]) if self._settings["gsd_dirs"] else None
                fut = self._jobs.get(k)
                if fut is None:
                    pool = self._get_pool()
                    if pool is not None:
                        try:
                            fut = pool.submit(_job, g, ep)
                            self._jobs[k] = fut
                        except Exception:
                            self._pool_dead = True
            out = None
            if fut is not None:
                try:
                    out = fut.result()
                except BrokenProcessPool:
                    self._pool_dead = True
            if out is None:
                out = _job(g, ep)
            res, prop, key, exp = out
            with self._lock:
                if k in self._results:
                    return self._results[k]
                keep = fut is None or self._jobs.get(k) is fut     # False: the workbook was reloaded meanwhile
                self._jobs.pop(k, None) if keep else None
                ctx = {"bs": build(prop, g.emf, g.pm), "prop": prop, "key": key, "exp": exp} if prop is not None else {}
                for r in (res.get("loads") or []) + ((res.get("service") or {}).get("rows") or []):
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
                if keep:
                    self._results[k] = res
                    self._ctx[k] = ctx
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
        # fixed-P capacity point (owner 2026-12-08): the library x phi surface at the load's own P along its moment
        # direction = the 'Sabit P oranı' column (M / this M)
        if ctx.get("lib") is not None and M > 1e-6:
            mc = ctx["lib"].m_along(L["Pu"], alpha)
            if mc is not None and math.isfinite(mc) and mc > 0:
                out["cap_cp"] = {"Pu": L["Pu"], "M": mc, "My": mc * math.cos(alpha), "Mz": mc * math.sin(alpha)}
        # My-Mz contours of the design surfaces at the ratio's P (= the capacity point's P), so each capacity point
        # lies on a drawn curve (owner 2026-12-08); the contours above stay at the load's own P
        for k, s, cap in (("mm_lib_r", ctx.get("lib"), out.get("cap_lib")), ("mm_gsd_r", ctx.get("gsd"), out.get("cap_gsd"))):
            if s is not None and cap:
                out[k] = {"P": cap["Pu"], "pts": s.contour(cap["Pu"])}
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
        write_csv(res, path, self._gamma())
        return path


SVC_TXT = {"hata": "çözülemedi", "gerekmez": "gerekmez", "saglar": "sağlıyor", "fss": "fss > 0,6 fy", "s": "s > s sınırı"}


def write_csv(res: dict, path: str, gamma_e: float = 1.0):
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
                                        "Oran GSD noktaları", "Oran sabit P (kütüphane)", "Fark %", "Pu / (Ag fck)"])
            for L in res["loads"]:
                w.writerow([L["name"], L.get("pier", ""), L["kind"], f(L["Pu"]), f(L["My"]), f(L["Mz"]), f(L["r_gsd"]),
                            f(L["r_lib"]), f(L.get("r_gsd_pts")), ("P dışında" if L.get("r_constp_out") else f(L.get("r_constp"))), f(L["diff"]), f(L.get("n_ratio"))])
        sv = res.get("service") or {}
        if sv.get("rows"):
            w.writerow([]); w.writerow(["Servis gerilmeleri, Servis 1 (AASHTO 2020 5.6.7)", f"γe {f(float(gamma_e))}",
                                        f"Ec {f(sv.get('Ec'))} MPa", f"Es {f(sv.get('Es'))} MPa",
                                        f"fr {f(sv.get('fr'))} MPa", f"0,6 fy {f(sv.get('fss_limit'))} MPa"])
            w.writerow(["Yük", "Ayak/eleman", "Pu", "My", "Mz", "σc en büyük basınç (MPa)", "fss (MPa)", "fss / 0,6 fy",
                        "Brüt çekme (MPa)", "Çekme / 0,8 fr", "dc (mm)", "h (mm)", "βs", "s (mm)", "s sınırı (mm)", "5.6.7"])
            for r in sv["rows"]:
                v, sl = service.verdict(r, gamma_e, sv["fss_limit"])
                w.writerow([r["name"], r.get("pier", ""), f(r["Pu"]), f(r["My"]), f(r["Mz"]), f(r.get("sc")), f(r.get("fss")),
                            f(r.get("fss_ratio")), f(r.get("ft_gross")), f(r.get("trig")), f(r.get("dc")), f(r.get("h")),
                            f(r.get("beta_s")), f(r.get("s")), f(sl), r.get("error") or SVC_TXT[v]])


def static_page(api: Api, out: str, views_per_group: int = 3):
    """Self-contained page with every result (no Python needed to view it): used for checks without a window."""
    data = {"state": api.state(), "results": {}, "views": {}}
    todo = [(b, g.sheet) for b in api._books for g in api._groups[b] if g.has_gsd]
    if todo:        # every group at once, as the window's 'Hepsini hesapla'
        with ThreadPoolExecutor(len(todo)) as tp:
            list(tp.map(lambda t: api.analyse(*t), todo))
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
        try:
            print(static_page(api, a.static))
        finally:
            api.close()
        return 0
    import webview
    _own_taskbar_id()
    icon = ICON if os.path.isfile(ICON) else None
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
        webview.start(smoke, api._window, private_mode=True, icon=icon)
    else:
        webview.start(private_mode=True, icon=icon)
    api.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
