"""Is the GSD result of a data sheet older than its MIDAS forces? (owner 2026-12-01; rule from the copies of that day)

1 names: every load of the force block (M_TESIR_BLOK) must have a GSD ratio row (M_GSD_ORAN) and back.
2 values, when the export named in the stamp is found and its file time equals the stamp's to the minute:
  Pu, My, Mz, Vy, T by name within 0.02 + 1e-6 |v| (GSD_OKU's LOAD_TOL; Vz left out: GSD prints Vy in its Vz column).
3 time, only when 2 could not run: a force read later than the export (to the minute) is 'possibly stale'.
States: 'ok', 'stale', 'maybe', 'none' (no GSD read).
"""
from __future__ import annotations

import re
from datetime import datetime

DT = re.compile(r"(\d{4}-\d{2}-\d{2} \d{2}:\d{2})")
TOL_ABS, TOL_REL = 0.02, 1e-6


def _times(text: str) -> list[datetime]:
    return [datetime.strptime(m, "%Y-%m-%d %H:%M") for m in DT.findall(text or "")]


def check(g, exp) -> dict:
    if not (g.stamp or "").strip():
        return {"state": "none", "lines": ["GSD okuması yok"]}
    lines, state = [], "ok"
    gsd_names = set(g.ratios)
    f_names = {L[0] for L in g.loads}
    only_f, only_g = sorted(f_names - gsd_names), sorted(gsd_names - f_names)
    if only_f or only_g:
        state = "stale"
        if only_f:
            lines.append(f"{len(only_f)} yük kuvvet bloğunda var, GSD sonucunda yok (ör. {only_f[0]})")
        if only_g:
            lines.append(f"{len(only_g)} yük GSD sonucunda var, kuvvet bloğunda yok (ör. {only_g[0]})")
    else:
        lines.append(f"{len(f_names)} yük adı iki tarafta aynı")

    st = _times(g.stamp)
    t_exp = st[0] if st else None                    # 2nd field of M_GSD_DAMGA = export file time
    forces = [(lab, t) for lab, txt in g.force_stamps for t in _times(txt)[:1]]
    values_done = False
    if exp is not None and exp.loads:
        t_file = datetime.fromtimestamp(exp.mtime).replace(second=0, microsecond=0) if exp.mtime else None
        if t_exp and t_file and t_file != t_exp:
            lines.append(f"dışa aktarım dosyası okumadan sonra değişmiş ({t_exp:%Y-%m-%d %H:%M} → {t_file:%Y-%m-%d %H:%M}): "
                         "GSD sonuçlarını yeniden okuyun")
            state = "stale" if state == "stale" else "maybe"
        ex = {L[0]: L for L in exp.loads}
        worst, n_bad = None, 0
        for L in g.loads:
            e = ex.get(L[0])
            if not e:
                continue
            for k, lab in ((1, "Pu"), (2, "My"), (3, "Mz"), (4, "Vy"), (6, "T")):
                d = abs(L[k] - (e[k] or 0.0))
                if d > TOL_ABS + TOL_REL * abs(L[k]):
                    n_bad += 1
                    if worst is None or d > worst[0]:
                        worst = (d, L[0], lab, L[k], e[k])
                    break
        values_done = True
        if n_bad:
            assert worst is not None  # set with every n_bad += 1
            state = "stale"
            lines.append(f"{n_bad} yükte kuvvet bloğu GSD girdisinden farklı; en büyük {worst[2]} {worst[3]:.2f} / GSD {worst[4]:.2f} ({worst[1]})")
        else:
            lines.append("yük değerleri GSD girdisiyle aynı (0,02 tolerans)")
    if t_exp and forces:
        late = [(lab, t) for lab, t in forces if t > t_exp]
        if late:
            lab, t = max(late, key=lambda x: x[1])
            if values_done and state == "ok":
                lines.append(f"kuvvetler GSD'den sonra yeniden okunmuş ({lab} {t:%Y-%m-%d %H:%M}), değerler aynı")
            elif not values_done:
                lines.append(f"kuvvetler GSD'den sonra okunmuş ({lab} {t:%Y-%m-%d %H:%M} > {t_exp:%Y-%m-%d %H:%M}); "
                             "dışa aktarım bulunamadığından değerler karşılaştırılamadı")
                if state == "ok":
                    state = "maybe"
        else:
            last = max(t for _l, t in forces)
            lines.append(f"son kuvvet okuması {last:%Y-%m-%d %H:%M}, GSD dışa aktarımı {t_exp:%Y-%m-%d %H:%M}")
    elif not forces:
        lines.append("kuvvet damgası yok (zaman karşılaştırılamadı)")
    return {"state": state, "lines": lines}
